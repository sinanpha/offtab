//! Application event sink for Word (`ApplicationEvents4`), Excel (`AppEvents`) and PowerPoint
//! (`EApplication`).
//!
//! Every app: before a save, strips identifying document properties when the user turned
//! that on in OffTab Setup (see `strip`).
//!
//! Word only: keeps blank tabs from vanishing.
//! Word silently closes the untouched blank document it created at startup (the Start
//! screen's "Blank document") as soon as any file is opened, even when other documents are
//! open, and it fires no `DocumentBeforeClose` for that. With tabs this looks like a tab
//! disappearing. An untitled blank document marked unsaved is never replaced, so:
//! - once Word has 2+ documents, every untitled blank document is marked unsaved;
//! - when an untitled document that is still blank is closed, it is marked saved again so
//!   Word does not ask to save an empty document.

use std::ffi::c_void;
use std::sync::atomic::{AtomicU32, Ordering};

use windows::core::{IUnknown, Interface, GUID, HRESULT};
use windows::Win32::Foundation::{E_NOINTERFACE, E_NOTIMPL, E_POINTER, S_OK};
use windows::Win32::System::Com::{
    IConnectionPoint, IConnectionPointContainer, IDispatch, DISPPARAMS,
};

use offtab_core::app::AppKind;

use crate::com::{dll_lock, dll_unlock};
use crate::office::{
    get_bool_prop, get_dispatch_prop, get_i32_prop, get_string_prop, put_bool_prop,
    variant_to_dispatch,
};

/// `Word.ApplicationEvents4`.
const IID_APPLICATION_EVENTS4: GUID = GUID::from_u128(0x00020A01_0000_0000_C000_000000000046);
/// `Excel.AppEvents`.
const IID_EXCEL_APP_EVENTS: GUID = GUID::from_u128(0x00024413_0000_0000_C000_000000000046);
/// `PowerPoint.EApplication`.
const IID_PPT_EAPPLICATION: GUID = GUID::from_u128(0x914934C2_5A91_11CF_8700_00AA0060263B);
const IID_IUNKNOWN: GUID = GUID::from_u128(0x00000000_0000_0000_C000_000000000046);
const IID_IDISPATCH: GUID = GUID::from_u128(0x00020400_0000_0000_C000_000000000046);

const DISPID_DOCUMENT_OPEN: i32 = 4;
const DISPID_DOCUMENT_BEFORE_CLOSE: i32 = 6;
const DISPID_NEW_DOCUMENT: i32 = 9;
/// `DocumentBeforeSave(Doc, SaveAsUI, Cancel)`.
const DISPID_DOCUMENT_BEFORE_SAVE: i32 = 8;
/// Excel `WorkbookBeforeSave(Wb, SaveAsUI, Cancel)`.
const DISPID_WORKBOOK_BEFORE_SAVE: i32 = 0x623;
/// PowerPoint `PresentationBeforeSave(Pres, Cancel)`.
const DISPID_PRESENTATION_BEFORE_SAVE: i32 = 2018;

/// What the sink does for one event.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) enum Action {
    ProtectBlank,
    ReleaseBlank,
    StripProperties,
}

/// The action for `dispid` from `app`'s event interface; `None` for every other event.
pub(crate) fn event_action(app: AppKind, dispid: i32) -> Option<Action> {
    match (app, dispid) {
        (AppKind::Word, DISPID_NEW_DOCUMENT | DISPID_DOCUMENT_OPEN) => Some(Action::ProtectBlank),
        (AppKind::Word, DISPID_DOCUMENT_BEFORE_CLOSE) => Some(Action::ReleaseBlank),
        (AppKind::Word, DISPID_DOCUMENT_BEFORE_SAVE)
        | (AppKind::Excel, DISPID_WORKBOOK_BEFORE_SAVE)
        | (AppKind::PowerPoint, DISPID_PRESENTATION_BEFORE_SAVE) => Some(Action::StripProperties),
        _ => None,
    }
}

fn events_iid(app: AppKind) -> GUID {
    match app {
        AppKind::Word => IID_APPLICATION_EVENTS4,
        AppKind::Excel => IID_EXCEL_APP_EVENTS,
        AppKind::PowerPoint => IID_PPT_EAPPLICATION,
    }
}

/// Opt-in diagnostics: appends to `%LOCALAPPDATA%\OffTab\addin-trace.log` while
/// `%LOCALAPPDATA%\OffTab\trace.on` exists (same switch as the host's trace).
fn trace(args: std::fmt::Arguments<'_>) {
    use std::io::Write;
    if cfg!(test) {
        return;
    }
    let Some(base) = std::env::var_os("LOCALAPPDATA") else {
        return;
    };
    let dir = std::path::Path::new(&base).join("OffTab");
    if !dir.join("trace.on").exists() {
        return;
    }
    if let Ok(mut f) = std::fs::OpenOptions::new()
        .create(true)
        .append(true)
        .open(dir.join("addin-trace.log"))
    {
        let _ = writeln!(f, "pid={} {}", std::process::id(), args);
    }
}

pub(crate) fn trace_connect(app: offtab_core::app::AppKind, mode: i32, app_null: bool) {
    trace(format_args!(
        "OnConnection app={app:?} mode={mode} application_null={app_null}"
    ));
}

/// What the sink knows about one document when deciding.
#[derive(Debug, Clone, Copy, PartialEq, Eq)]
pub(crate) struct DocFacts {
    pub untitled: bool,
    pub blank: bool,
    pub saved: bool,
}

/// Mark a document unsaved so a file opened next cannot replace it.
pub(crate) fn should_protect(doc_count: i32, f: DocFacts) -> bool {
    doc_count >= 2 && f.untitled && f.blank && f.saved
}

/// Mark a closing document saved again: nothing in it to lose, so no "Save?" prompt.
pub(crate) fn should_release_on_close(f: DocFacts) -> bool {
    f.untitled && f.blank && !f.saved
}

/// Reads the facts of `doc`; `None` when any COM call fails (then nothing is changed).
unsafe fn doc_facts(doc: &IDispatch) -> Option<DocFacts> {
    let untitled = get_string_prop(doc, "Path")?.is_empty();
    let saved = get_bool_prop(doc, "Saved")?;
    let blank = if untitled {
        // Only the main story (no header/footer/comment text), no text in it, no shapes.
        let stories =
            get_dispatch_prop(doc, "StoryRanges").and_then(|s| get_i32_prop(&s, "Count"))?;
        let end = get_dispatch_prop(doc, "Content").and_then(|r| get_i32_prop(&r, "End"))?;
        let shapes = get_dispatch_prop(doc, "Shapes").and_then(|s| get_i32_prop(&s, "Count"))?;
        stories <= 1 && end <= 1 && shapes == 0
    } else {
        false
    };
    Some(DocFacts {
        untitled,
        blank,
        saved,
    })
}

unsafe fn protect_blank_documents(any_doc: &IDispatch) {
    let Some(app) = get_dispatch_prop(any_doc, "Application") else {
        trace(format_args!("protect: no Application"));
        return;
    };
    let Some(docs) = get_dispatch_prop(&app, "Documents") else {
        trace(format_args!("protect: no Documents"));
        return;
    };
    let Some(count) = get_i32_prop(&docs, "Count") else {
        trace(format_args!("protect: no Count"));
        return;
    };
    trace(format_args!("protect: count={count}"));
    if count < 2 {
        return;
    }
    for i in 1..=count.min(256) {
        let Some(doc) = crate::office::get_item_dispatch(&docs, i) else {
            continue;
        };
        let facts = doc_facts(&doc);
        let protect = facts.is_some_and(|f| should_protect(count, f));
        let ok = protect && put_bool_prop(&doc, "Saved", false);
        trace(format_args!(
            "protect doc#{i}/{count} facts={facts:?} protect={protect} ok={ok}"
        ));
    }
}

unsafe fn release_if_blank(doc: &IDispatch) {
    let facts = doc_facts(doc);
    let release = facts.is_some_and(should_release_on_close);
    let ok = release && put_bool_prop(doc, "Saved", true);
    trace(format_args!(
        "before-close facts={facts:?} release={release} ok={ok}"
    ));
}

// ---------------------------------------------------------------------------
// Sink object (IDispatch for ApplicationEvents4)
// ---------------------------------------------------------------------------

#[repr(C)]
struct SinkVtbl {
    query_interface:
        unsafe extern "system" fn(*mut c_void, *const GUID, *mut *mut c_void) -> HRESULT,
    add_ref: unsafe extern "system" fn(*mut c_void) -> u32,
    release: unsafe extern "system" fn(*mut c_void) -> u32,
    get_type_info_count: unsafe extern "system" fn(*mut c_void, *mut u32) -> HRESULT,
    get_type_info: unsafe extern "system" fn(*mut c_void, u32, u32, *mut *mut c_void) -> HRESULT,
    get_ids_of_names: unsafe extern "system" fn(
        *mut c_void,
        *const GUID,
        *const *const u16,
        u32,
        u32,
        *mut i32,
    ) -> HRESULT,
    invoke: unsafe extern "system" fn(
        *mut c_void,
        i32,
        *const GUID,
        u32,
        u16,
        *mut DISPPARAMS,
        *mut c_void,
        *mut c_void,
        *mut u32,
    ) -> HRESULT,
}

static SINK_VTBL: SinkVtbl = SinkVtbl {
    query_interface: sink_query_interface,
    add_ref: sink_add_ref,
    release: sink_release,
    get_type_info_count: sink_get_type_info_count,
    get_type_info: sink_get_type_info,
    get_ids_of_names: sink_get_ids_of_names,
    invoke: sink_invoke,
};

#[repr(C)]
struct EventSink {
    vtbl: *const SinkVtbl,
    refs: AtomicU32,
    app: AppKind,
}

impl EventSink {
    fn new_raw(app: AppKind) -> *mut Self {
        dll_lock();
        Box::into_raw(Box::new(Self {
            vtbl: &SINK_VTBL,
            refs: AtomicU32::new(1),
            app,
        }))
    }
}

unsafe extern "system" fn sink_query_interface(
    this: *mut c_void,
    riid: *const GUID,
    ppv: *mut *mut c_void,
) -> HRESULT {
    if ppv.is_null() || riid.is_null() {
        return E_POINTER;
    }
    *ppv = std::ptr::null_mut();
    let app = (*(this as *const EventSink)).app;
    if *riid == IID_IUNKNOWN || *riid == IID_IDISPATCH || *riid == events_iid(app) {
        *ppv = this;
        sink_add_ref(this);
        S_OK
    } else {
        E_NOINTERFACE
    }
}

unsafe extern "system" fn sink_add_ref(this: *mut c_void) -> u32 {
    let obj = &*(this as *const EventSink);
    obj.refs.fetch_add(1, Ordering::Relaxed) + 1
}

unsafe extern "system" fn sink_release(this: *mut c_void) -> u32 {
    let obj = &*(this as *const EventSink);
    let remaining = obj.refs.fetch_sub(1, Ordering::Release) - 1;
    if remaining == 0 {
        std::sync::atomic::fence(Ordering::Acquire);
        drop(Box::from_raw(this as *mut EventSink));
        dll_unlock();
    }
    remaining
}

unsafe extern "system" fn sink_get_type_info_count(_this: *mut c_void, n: *mut u32) -> HRESULT {
    if !n.is_null() {
        *n = 0;
    }
    S_OK
}

unsafe extern "system" fn sink_get_type_info(
    _this: *mut c_void,
    _i: u32,
    _lcid: u32,
    out: *mut *mut c_void,
) -> HRESULT {
    if !out.is_null() {
        *out = std::ptr::null_mut();
    }
    E_NOTIMPL
}

unsafe extern "system" fn sink_get_ids_of_names(
    _this: *mut c_void,
    _riid: *const GUID,
    _names: *const *const u16,
    _n: u32,
    _lcid: u32,
    _ids: *mut i32,
) -> HRESULT {
    E_NOTIMPL
}

unsafe extern "system" fn sink_invoke(
    this: *mut c_void,
    dispid: i32,
    _riid: *const GUID,
    _lcid: u32,
    _flags: u16,
    params: *mut DISPPARAMS,
    _result: *mut c_void,
    _excep: *mut c_void,
    _arg_err: *mut u32,
) -> HRESULT {
    if params.is_null() {
        return S_OK;
    }
    let app = (*(this as *const EventSink)).app;
    // Never let a panic cross into Office.
    let _ = std::panic::catch_unwind(|| {
        let p = &*params;
        if p.rgvarg.is_null() {
            return;
        }
        // Selection/window events fire constantly: ignore them before touching anything.
        let Some(action) = event_action(app, dispid) else {
            return;
        };
        if action == Action::StripProperties {
            let on = crate::strip::enabled();
            trace(format_args!("before-save app={app:?} strip_enabled={on}"));
            if !on {
                return;
            }
        }
        let args = std::slice::from_raw_parts(p.rgvarg, p.cArgs as usize);
        // Every handled event has exactly one object argument (the document); the others
        // (`SaveAsUI`, `Cancel`) are `VT_BOOL` values or references, so take it by type.
        let Some(doc) = args.iter().find_map(|v| variant_to_dispatch(v)) else {
            trace(format_args!("event dispid={dispid}: no Doc argument"));
            return;
        };
        match action {
            Action::ProtectBlank => protect_blank_documents(&doc),
            Action::ReleaseBlank => release_if_blank(&doc),
            Action::StripProperties => {
                let (flag, cleared) = crate::strip::strip_document(&doc);
                trace(format_args!(
                    "before-save app={app:?} remove_personal_info={flag} cleared={cleared}"
                ));
            }
        }
    });
    S_OK
}

// ---------------------------------------------------------------------------
// Connection
// ---------------------------------------------------------------------------

/// An `Advise`d sink. Plain integers so the add-in state stays `Send`.
pub(crate) struct Connection {
    cp_raw: usize,
    cookie: u32,
}

/// Subscribes to `application`'s application events (`app` picks the interface).
///
/// # Safety
/// `application` must be that app's live `Application` object, on its UI thread.
pub(crate) unsafe fn connect(application: &IDispatch, app: AppKind) -> Option<Connection> {
    let container: IConnectionPointContainer = match application.cast() {
        Ok(c) => c,
        Err(e) => {
            trace(format_args!("connect: no IConnectionPointContainer ({e})"));
            return None;
        }
    };
    let cp: IConnectionPoint = match container.FindConnectionPoint(&events_iid(app)) {
        Ok(cp) => cp,
        Err(e) => {
            trace(format_args!("connect: FindConnectionPoint failed ({e})"));
            return None;
        }
    };
    // Takes over the sink's initial reference; Office keeps its own after `Advise`.
    let sink = IUnknown::from_raw(EventSink::new_raw(app) as *mut c_void);
    let cookie = match cp.Advise(&sink) {
        Ok(c) => c,
        Err(e) => {
            trace(format_args!("connect: Advise failed ({e})"));
            return None;
        }
    };
    trace(format_args!("connect: {app:?} advised cookie={cookie}"));
    Some(Connection {
        cp_raw: cp.into_raw() as usize,
        cookie,
    })
}

impl Connection {
    /// Unsubscribes and drops the connection point (Office then releases the sink).
    ///
    /// # Safety
    /// Call on the Office app's UI thread.
    pub(crate) unsafe fn disconnect(self) {
        let cp = IConnectionPoint::from_raw(self.cp_raw as *mut c_void);
        let _ = cp.Unadvise(self.cookie);
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    const BLANK_NEW: DocFacts = DocFacts {
        untitled: true,
        blank: true,
        saved: true,
    };

    #[test]
    fn protects_blank_untitled_documents_only_when_tabbed() {
        assert!(
            !should_protect(1, BLANK_NEW),
            "a lone blank doc keeps Word's own behaviour"
        );
        assert!(should_protect(2, BLANK_NEW));
        assert!(!should_protect(
            3,
            DocFacts {
                blank: false,
                ..BLANK_NEW
            }
        ));
        assert!(!should_protect(
            3,
            DocFacts {
                untitled: false,
                ..BLANK_NEW
            }
        ));
        assert!(!should_protect(
            3,
            DocFacts {
                saved: false,
                ..BLANK_NEW
            }
        ));
    }

    #[test]
    fn before_save_strips_properties_in_every_app() {
        use offtab_core::app::AppKind::*;
        assert_eq!(event_action(Word, 8), Some(Action::StripProperties));
        assert_eq!(event_action(Excel, 0x623), Some(Action::StripProperties));
        assert_eq!(
            event_action(PowerPoint, 2018),
            Some(Action::StripProperties)
        );
        // Word's blank-tab rules stay Word-only.
        assert_eq!(event_action(Word, 4), Some(Action::ProtectBlank));
        assert_eq!(event_action(Word, 9), Some(Action::ProtectBlank));
        assert_eq!(event_action(Word, 6), Some(Action::ReleaseBlank));
        assert_eq!(event_action(Excel, 4), None);
        assert_eq!(event_action(PowerPoint, 8), None);
        // Selection/window events are ignored.
        assert_eq!(event_action(Word, 12), None);
    }

    #[test]
    fn releases_only_blank_untitled_unsaved_documents_on_close() {
        let protected = DocFacts {
            saved: false,
            ..BLANK_NEW
        };
        assert!(should_release_on_close(protected));
        assert!(!should_release_on_close(DocFacts {
            blank: false,
            ..protected
        }));
        assert!(!should_release_on_close(DocFacts {
            untitled: false,
            ..protected
        }));
        assert!(!should_release_on_close(BLANK_NEW));
    }
}
