use std::cell::RefCell;
use std::collections::VecDeque;
use std::ffi::c_void;
use std::rc::Rc;
use std::sync::atomic::{AtomicIsize, Ordering};
use std::sync::Once;
use std::time::Instant;

use offtab_core::app::AppKind;
use offtab_core::layout::{self, Hit, Rect, TabSlide};
use windows::core::{w, PCWSTR};
use windows::Win32::Foundation::{HWND, LPARAM, LRESULT, POINT, RECT, WPARAM};
use windows::Win32::Graphics::Gdi::{
    BeginPaint, ClientToScreen, CombineRgn, CreateRectRgn, DeleteObject, EndPaint, GetMonitorInfoW,
    InvalidateRect, MonitorFromWindow, ScreenToClient, SetWindowRgn, HBRUSH, MONITORINFO,
    MONITOR_DEFAULTTONEAREST, PAINTSTRUCT, RGN_DIFF,
};
use windows::Win32::System::LibraryLoader::GetModuleHandleW;
use windows::Win32::System::Threading::GetCurrentThreadId;
use windows::Win32::UI::HiDpi::GetDpiForWindow;
use windows::Win32::UI::Input::KeyboardAndMouse::{
    GetAsyncKeyState, GetCapture, ReleaseCapture, SetCapture, TrackMouseEvent, TME_LEAVE,
    TME_NONCLIENT, TRACKMOUSEEVENT, VK_ESCAPE,
};
use windows::Win32::UI::WindowsAndMessaging::{
    AppendMenuW, CreatePopupMenu, CreateWindowExW, DefWindowProcW, DestroyMenu, DestroyWindow,
    GetAncestor, GetClassNameW, GetClientRect, GetCursorPos, GetForegroundWindow,
    GetWindowLongPtrW, GetWindowRect, GetWindowThreadProcessId, IsIconic, IsWindow,
    IsWindowVisible, IsZoomed, KillTimer, LoadCursorW, PostMessageW, RegisterClassExW,
    SendMessageW, SetForegroundWindow, SetTimer, SetWindowLongPtrW, SetWindowPos, ShowWindow,
    TrackPopupMenu, WindowFromPoint, CREATESTRUCTW, CS_DBLCLKS, CS_HREDRAW, CS_VREDRAW, GA_ROOT,
    GWLP_USERDATA, HTCAPTION, HTCLOSE, HTMAXBUTTON, HTMINBUTTON, HWND_TOP, IDC_ARROW,
    MA_NOACTIVATE, MF_GRAYED, MF_SEPARATOR, MF_STRING, NCCALCSIZE_PARAMS, SIZE_MAXIMIZED,
    SIZE_MINIMIZED, SIZE_RESTORED, SWP_ASYNCWINDOWPOS, SWP_FRAMECHANGED, SWP_NOACTIVATE,
    SWP_NOMOVE, SWP_NOSIZE, SWP_NOZORDER, SW_HIDE, SW_RESTORE, SW_SHOWMAXIMIZED, SW_SHOWNA,
    SW_SHOWNOACTIVATE, TPM_NONOTIFY, TPM_RETURNCMD, TPM_RIGHTBUTTON, WINDOWPOS, WM_ACTIVATE,
    WM_CAPTURECHANGED, WM_CLOSE, WM_DISPLAYCHANGE, WM_DPICHANGED, WM_ENTERSIZEMOVE, WM_ERASEBKGND,
    WM_EXITSIZEMOVE, WM_LBUTTONDOWN, WM_LBUTTONUP, WM_MBUTTONDOWN, WM_MOUSEACTIVATE, WM_MOUSEMOVE,
    WM_MOUSEWHEEL, WM_MOVING, WM_NCACTIVATE, WM_NCCALCSIZE, WM_NCCREATE, WM_NCDESTROY,
    WM_NCHITTEST, WM_NCLBUTTONDBLCLK, WM_NCLBUTTONDOWN, WM_NCMOUSELEAVE, WM_NCMOUSEMOVE,
    WM_NCRBUTTONUP, WM_PAINT, WM_RBUTTONUP, WM_SETTINGCHANGE, WM_SIZE, WM_TIMER,
    WM_WINDOWPOSCHANGED, WNDCLASSEXW, WS_CLIPCHILDREN, WS_EX_APPWINDOW, WS_EX_NOACTIVATE,
    WS_EX_TOOLWINDOW, WS_OVERLAPPEDWINDOW,
};

use crate::preview::{PreviewCard, TabPreview};
use crate::render::{TabStripRenderer, ThemeMode};

/// `WM_MOUSELEAVE` from `winuser.h` (delivered after `TrackMouseEvent(TME_LEAVE)`).
const WM_MOUSELEAVE: u32 = 0x02A3;
const CMD_DETACH: u32 = 1;
const CMD_MERGE_ALL: u32 = 3;
const TIMER_TOOLTIP: usize = 1;
/// Frame tick of the sliding-tab animation.
const TIMER_SLIDE: usize = 2;
const SLIDE_FRAME_MS: u32 = 16;
const TOOLTIP_DELAY_MS: u32 = 450;
/// Delay before the hover card follows the mouse to the next tab while it is showing.
const TOOLTIP_SWAP_DELAY_MS: u32 = 30;

/// User action translated from a mouse click, drag, or tab context menu in the tab strip.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum FrameMsg {
    SelectTab(usize),
    CloseTab(usize),
    NewTab,
    Minimize,
    ToggleMaximize,
    CloseGroup,
    Detach(usize),
    /// Bring every other group of this app, and any stray window of it, into this group.
    MergeAll,
    ReorderTab {
        from: usize,
        to: usize,
    },
    FinishTabDrag,
    BeginTearOff {
        index: usize,
        screen_x: i32,
        screen_y: i32,
    },
    /// The cursor moved while a torn-off group follows it (screen coordinates).
    TearOffMoved {
        screen_x: i32,
        screen_y: i32,
    },
    /// The torn-off group was let go at this screen point (`drop`: on a strip there, if any),
    /// or the drag was cut short by a lost capture (`drop: false`: it stays where it is).
    EndTearOff {
        screen_x: i32,
        screen_y: i32,
        drop: bool,
    },
    /// The strip was moved by its empty area and let go on strip window `target` of the
    /// same app: the whole group joins that strip's group at `slot`.
    DropGroupOn {
        target: HWND,
        slot: usize,
    },
}

/// A group frame following the cursor (a torn-off tab's new group, or this group itself).
#[derive(Clone, Copy, Debug)]
struct TearOffDrag {
    hwnd: HWND,
    grab_x: i32,
    grab_y: i32,
    /// The cursor point last reported, so a still cursor isn't reported again.
    last: Option<(i32, i32)>,
}

#[derive(Clone, Copy, Debug)]
struct TabDrag {
    index: usize,
    start_x: i32,
    start_y: i32,
    /// Cursor x minus the dragged tab's left edge, so the tab stays under the same spot.
    grab_dx: i32,
    active: bool,
    tear_off: Option<TearOffDrag>,
    tear_off_requested: bool,
}

struct ViewState {
    titles: Vec<String>,
    previews: Vec<TabPreview>,
    /// The app has other groups to fold into this one ("merge all" enabled).
    can_merge: bool,
    active: Option<usize>,
    active_doc: Option<HWND>,
    attached_docs: Vec<HWND>,
    scroll_x: i32,
    hover: Hit,
    drop_indicator: Option<usize>,
    /// Tabs gliding to their slots while one is dragged (and the dropped one settling).
    slide: TabSlide,
    /// When the slide timer last ticked; `None` while it is stopped.
    slide_tick: Option<Instant>,
    /// Tab painted above the others: the dragged one, until it has settled.
    raised: Option<usize>,
    tooltip_tab: Option<usize>,
    pressed_hit: Option<Hit>,
    drag_tab: Option<TabDrag>,
    tracking_leave: bool,
    tracking_nc_leave: bool,
    was_minimized: bool,
    in_size_move: bool,
    /// Set when the empty strip is pressed, cleared once Windows' move loop ended (a real
    /// move): on release, a press that did not move the group still focuses its document.
    caption_click_pending: bool,
    /// While the strip is moved by its empty area: the other strip showing the drop slot.
    group_drop: Option<HWND>,
    suppress_doc_sync: bool,
    last_doc_rect: Option<(isize, Rect)>,
    last_rgn_key: Option<(i32, i32, i32, i32, i32, i32)>,
    /// Office window to hand the foreground back to on button-up, for strip clicks that
    /// must not leave keyboard focus on the strip (see `WM_LBUTTONDOWN`).
    refocus_on_up: Option<HWND>,
}

struct FrameInner {
    hollow_body: bool,
    view: RefCell<ViewState>,
    renderer: RefCell<Option<TabStripRenderer>>,
    tooltip: RefCell<PreviewCard>,
    queue: RefCell<VecDeque<FrameMsg>>,
}

/// Top-level tab strip frame window for one Office application.
pub struct Frame {
    hwnd: HWND,
    inner: Rc<FrameInner>,
}

impl Frame {
    pub fn create(app: AppKind) -> windows::core::Result<Frame> {
        Self::create_with_mode(app, true)
    }

    pub fn create_with_mode(app: AppKind, hollow_body: bool) -> windows::core::Result<Frame> {
        register_class(app)?;

        let inner = Rc::new(FrameInner {
            hollow_body,
            view: RefCell::new(ViewState {
                titles: Vec::new(),
                previews: Vec::new(),
                can_merge: false,
                active: None,
                active_doc: None,
                attached_docs: Vec::new(),
                scroll_x: 0,
                hover: Hit::Nothing,
                drop_indicator: None,
                slide: TabSlide::default(),
                slide_tick: None,
                raised: None,
                tooltip_tab: None,
                pressed_hit: None,
                drag_tab: None,
                tracking_leave: false,
                tracking_nc_leave: false,
                was_minimized: false,
                in_size_move: false,
                caption_click_pending: false,
                group_drop: None,
                suppress_doc_sync: false,
                last_doc_rect: None,
                last_rgn_key: None,
                refocus_on_up: None,
            }),
            renderer: RefCell::new(None),
            tooltip: RefCell::new(PreviewCard::new()),
            queue: RefCell::new(VecDeque::new()),
        });

        let class_wide = to_wide(window_class_name(app));
        let title_wide = to_wide(app.display_name());
        // SAFETY: `GetModuleHandleW(None)` returns the current executable's HMODULE.
        let hinstance = unsafe { GetModuleHandleW(None)? };

        let raw_inner = Rc::into_raw(Rc::clone(&inner));
        // Use WS_OVERLAPPEDWINDOW | WS_CLIPCHILDREN and strip the OS non-client chrome via
        // WM_NCCALCSIZE for drag/resize/maximize. In hollow host mode, use WS_EX_TOOLWINDOW so
        // `Frame` never creates a duplicate taskbar/dock button — the active Office document
        // itself owns the single taskbar/dock entry under the real pinned Word/Excel/PPT icon.
        // WS_EX_NOACTIVATE: a click never makes a strip the foreground window. All strips
        // share one thread, and a click that activates this thread raises whichever strip is
        // its active window — another app's strip, which then took the click ("+" on Excel
        // opened a Word document). The Office document keeps the focus; capture for tab drags
        // still works while the button is held.
        let ex_style = if hollow_body {
            WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE
        } else {
            WS_EX_APPWINDOW
        };
        // SAFETY: class is registered above; `raw_inner` is stored in GWLP_USERDATA in WM_NCCREATE
        // and reclaimed in WM_NCDESTROY.
        let hwnd = unsafe {
            CreateWindowExW(
                ex_style,
                PCWSTR(class_wide.as_ptr()),
                PCWSTR(title_wide.as_ptr()),
                WS_OVERLAPPEDWINDOW | WS_CLIPCHILDREN,
                160,
                120,
                900,
                220,
                None,
                None,
                Some(hinstance.into()),
                Some(raw_inner as *const c_void),
            )
        };
        let hwnd = match hwnd {
            Ok(h) => h,
            Err(e) => {
                // Creation failed before WM_NCDESTROY could reclaim the Rc.
                // SAFETY: `raw_inner` was created with `Rc::into_raw` above and not reclaimed.
                unsafe { drop(Rc::from_raw(raw_inner)) };
                return Err(e);
            }
        };

        let renderer = TabStripRenderer::new(app)?;
        crate::trace::log(format_args!(
            "frame {:?} theme {:?}",
            hwnd.0,
            renderer.theme()
        ));
        *inner.renderer.borrow_mut() = Some(renderer);

        // Force WM_NCCALCSIZE so the non-client frame is removed before first paint.
        // SAFETY: live window handle; SWP_FRAMECHANGED only recomputes the frame geometry.
        let _ = unsafe {
            SetWindowPos(
                hwnd,
                None,
                0,
                0,
                0,
                0,
                SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_FRAMECHANGED,
            )
        };
        update_window_region(hwnd, &inner);

        Ok(Frame { hwnd, inner })
    }

    pub fn hwnd(&self) -> HWND {
        self.hwnd
    }

    pub fn dpi(&self) -> u32 {
        window_dpi(self.hwnd)
    }

    pub fn is_maximized(&self) -> bool {
        // SAFETY: read-only maximized state query on live handle.
        unsafe { IsZoomed(self.hwnd).as_bool() }
    }

    pub fn is_in_size_move(&self) -> bool {
        self.inner.view.borrow().in_size_move
    }

    pub fn rect(&self) -> Option<Rect> {
        client_rect_screen(self.hwnd)
    }

    pub fn document_rect(&self) -> Option<Rect> {
        // SAFETY: read-only iconic check; minimized frames report (-32000, -32000).
        if unsafe { IsIconic(self.hwnd).as_bool() } {
            return None;
        }
        let client = self.rect()?;
        if !is_valid_frame_rect(client) {
            return None;
        }
        let dpi = self.dpi();
        let border = frame_border_px(self.hwnd, self.inner.hollow_body, dpi);
        Some(layout::document_rect_with_border(client, dpi, border))
    }

    /// Returns `true` when the tab group is currently minimized (either `Frame` itself is
    /// iconic or hidden while the active Office document is minimized on the taskbar/dock).
    pub fn is_minimized_group(&self) -> bool {
        self.inner.view.borrow().was_minimized
            || unsafe { IsIconic(self.hwnd).as_bool() }
            || !unsafe { IsWindowVisible(self.hwnd).as_bool() }
    }

    /// Hides the tab strip and every inactive attached Office window synchronously when
    /// minimizing the group. The active Office window is minimized separately (`SC_MINIMIZE`)
    /// so it remains the single taskbar/dock preview (Chrome-style) without Windows bouncing
    /// focus to `Frame` or an inactive tab behind it.
    pub fn hide_for_minimize(&self) {
        let inactive_docs: Vec<HWND> = {
            let mut v = self.inner.view.borrow_mut();
            v.was_minimized = true;
            v.attached_docs
                .iter()
                .copied()
                .filter(|&h| Some(h) != v.active_doc)
                .collect()
        };
        // SAFETY: hide the strip first (preserving maximized state) so focus cannot fall back to it.
        let _ = unsafe { ShowWindow(self.hwnd, SW_HIDE) };
        for doc in inactive_docs {
            // SAFETY: synchronous SWP_HIDEWINDOW ensures inactive tabs are invisible before
            // active_doc minimizes without sending WM_SHOWWINDOW(FALSE) to Excel's NetUI chrome.
            unsafe {
                // Cloaked tabs are already invisible and off the taskbar: keep them rendered.
                if IsWindow(Some(doc)).as_bool()
                    && IsWindowVisible(doc).as_bool()
                    && !crate::cloak::is_cloaked(doc)
                {
                    crate::win::window::hide_window_pos(doc);
                }
            }
        }
    }

    /// Restores the frame if it is currently minimized (`IsIconic`) or hidden for minimize.
    /// When `restore_active_doc` is `false`, suppresses `WM_SIZE` / `WM_WINDOWPOSCHANGED` from
    /// touching the previous `active_doc` because the caller is about to adopt or switch tabs
    /// and call `sync_group`.
    pub fn restore_if_minimized(&self, restore_active_doc: bool) -> bool {
        // SAFETY: read-only state checks on live frame handle.
        let iconic = unsafe { IsIconic(self.hwnd).as_bool() };
        let hidden_min = self.inner.view.borrow().was_minimized
            || !unsafe { IsWindowVisible(self.hwnd).as_bool() };
        if !iconic && !hidden_min {
            return false;
        }
        {
            let mut v = self.inner.view.borrow_mut();
            v.was_minimized = false;
            v.last_doc_rect = None;
            if !restore_active_doc {
                v.suppress_doc_sync = true;
            }
        }
        // SAFETY: live window handle; SW_SHOWNA preserves maximized state without stealing focus.
        let _ = unsafe {
            if iconic {
                ShowWindow(self.hwnd, SW_RESTORE)
            } else {
                ShowWindow(self.hwnd, SW_SHOWNA)
            }
        };
        if !restore_active_doc {
            self.inner.view.borrow_mut().suppress_doc_sync = false;
        }
        update_window_region(self.hwnd, &self.inner);
        invalidate_strip(self.hwnd, self.inner.hollow_body);
        true
    }

    pub fn set_geometry(&self, r: Rect) {
        let w = r.width().max(1);
        let h = r.height().max(1);
        // SAFETY: live window handle; plain position/size update.
        let _ = unsafe {
            SetWindowPos(
                self.hwnd,
                None,
                r.left,
                r.top,
                w,
                h,
                SWP_NOZORDER | SWP_NOACTIVATE,
            )
        };
        update_window_region(self.hwnd, &self.inner);
    }

    /// The (restored) group rect that puts the strip right above `doc` and the border around it.
    pub fn group_rect_around_document(&self, doc: Rect) -> Rect {
        let dpi = self.dpi();
        let border = if self.inner.hollow_body {
            layout::scale(layout::FRAME_BORDER_DIP, dpi)
        } else {
            0
        };
        layout::group_rect_around_document(doc, dpi, border)
    }

    /// Moves the whole group to `group` (un-maximizing it first) because the user or Windows
    /// Snap moved the Office document itself. With `keep_doc` the document is left exactly where
    /// it is: it is mid-drag in its own move / size loop, and repositioning it would fight the
    /// user. Otherwise the document (and the cloaked tabs) are fitted below the strip.
    pub fn move_group_to(&self, group: Rect, keep_doc: bool) {
        let size_before = window_size(self.hwnd);
        self.inner.view.borrow_mut().suppress_doc_sync = true;
        // SAFETY: live frame handle; SW_SHOWNOACTIVATE restores a maximized frame in place
        // without activating it (the Office document keeps focus).
        if unsafe { IsZoomed(self.hwnd).as_bool() } {
            let _ = unsafe { ShowWindow(self.hwnd, SW_SHOWNOACTIVATE) };
        }
        self.set_geometry(group);
        let doc_rect = self.document_rect();
        {
            let mut v = self.inner.view.borrow_mut();
            v.suppress_doc_sync = false;
            if keep_doc {
                // The document already sits there: keep a later plain sync from moving it.
                v.last_doc_rect = v.active_doc.zip(doc_rect).map(|(d, r)| (d.0 as isize, r));
            }
        }
        if !keep_doc {
            sync_active_doc_for(self.hwnd, &self.inner, None, true);
        }
        // A plain move keeps what is drawn (DWM moves the pixels): repainting the strip on
        // every mouse move of a document drag is wasted work. A new size re-lays it out.
        if window_size(self.hwnd) != size_before {
            invalidate_frame(self.hwnd, self.inner.hollow_body);
        }
    }

    pub fn set_tabs(&self, titles: Vec<String>, active: Option<usize>) {
        let (w, _) = client_size(self.hwnd);
        let dpi = window_dpi(self.hwnd);
        let mut view = self.inner.view.borrow_mut();
        let active_or_count_changed = view.active != active || view.titles.len() != titles.len();
        if view.previews.len() != titles.len() {
            view.previews = titles
                .iter()
                .map(|t| TabPreview {
                    title: t.clone(),
                    ..TabPreview::default()
                })
                .collect();
        }
        view.titles = titles;
        view.active = active;
        let count = view.titles.len();
        view.slide.sync_len(count);
        if view.raised.is_some_and(|r| r >= count) {
            view.raised = None;
        }
        if w > 0 {
            let sl = layout::strip_layout(w, view.titles.len(), dpi, view.scroll_x);
            view.scroll_x = sl.scroll_x;
            if active_or_count_changed {
                if let Some(active_idx) = active {
                    view.scroll_x = layout::ensure_tab_visible(
                        w,
                        view.titles.len(),
                        dpi,
                        view.scroll_x,
                        active_idx,
                    );
                }
            }
        }
    }

    /// Sets what each tab's hover card shows (name, location, window to thumbnail),
    /// in strip order.
    pub fn set_previews(&self, previews: Vec<TabPreview>) {
        self.inner.view.borrow_mut().previews = previews;
    }

    /// Whether the app has other groups this one can fold in (enables "merge all").
    pub fn set_can_merge(&self, can_merge: bool) {
        self.inner.view.borrow_mut().can_merge = can_merge;
    }

    #[cfg(test)]
    pub fn can_merge(&self) -> bool {
        self.inner.view.borrow().can_merge
    }

    /// Associates the active Office window and every attached Office window in this group
    /// without moving them immediately (caller positions/activates the active tab explicitly).
    pub fn set_group_docs(&self, active: Option<HWND>, attached: Vec<HWND>) {
        let mut view = self.inner.view.borrow_mut();
        view.active_doc = active;
        view.attached_docs = attached;
        view.last_doc_rect = None;
    }

    /// Associates the currently active Office document window without moving it immediately.
    pub fn set_active_doc_only(&self, doc: Option<HWND>) {
        let mut view = self.inner.view.borrow_mut();
        view.active_doc = doc;
        view.last_doc_rect = None;
    }

    /// Associates the currently active Office document window so `WM_WINDOWPOSCHANGED`
    /// keeps it positioned snugly inside the frame's hollow cutout.
    pub fn set_active_doc(&self, doc: Option<HWND>) {
        self.set_active_doc_only(doc);
        sync_active_doc_for(self.hwnd, &self.inner, None, true);
    }

    pub fn show(&self) {
        // SAFETY: live window handle. SW_SHOWNA: the Office document keeps the focus, and the
        // strip does not become its thread's active window (which would make the first click
        // on it skip WM_MOUSEACTIVATE and steal the foreground).
        let _ = unsafe { ShowWindow(self.hwnd, SW_SHOWNA) };
        update_window_region(self.hwnd, &self.inner);
        self.redraw();
    }

    pub fn show_maximized(&self) {
        // SAFETY: live window handle; starts directly maximized on monitor work area.
        let _ = unsafe { ShowWindow(self.hwnd, SW_SHOWMAXIMIZED) };
        update_window_region(self.hwnd, &self.inner);
        self.redraw();
    }

    pub fn hide(&self) {
        // SAFETY: live window handle; hides the strip temporarily (e.g. PowerPoint slideshow).
        let _ = unsafe { ShowWindow(self.hwnd, SW_HIDE) };
    }

    pub fn redraw(&self) {
        invalidate_strip(self.hwnd, self.inner.hollow_body);
    }

    pub fn has_pending_msgs(&self) -> bool {
        !self.inner.queue.borrow().is_empty()
    }

    pub fn drain_msgs(&self) -> Vec<FrameMsg> {
        self.inner.queue.borrow_mut().drain(..).collect()
    }

    pub fn is_dragging_tab(&self) -> bool {
        self.inner.view.borrow().drag_tab.is_some()
    }

    /// Makes the group frame `frame_to_move` follow the cursor for the rest of this strip's
    /// tab drag, `(grab_x, grab_y)` from its window's top-left corner. Returns `false` if the
    /// user already released the mouse button before `App` processed `BeginTearOff`.
    pub fn attach_tear_off_drag(&self, frame_to_move: HWND, grab_x: i32, grab_y: i32) -> bool {
        let hwnd = frame_to_move;
        let mut v = self.inner.view.borrow_mut();
        if let Some(ref mut drag) = v.drag_tab {
            drag.tear_off = Some(TearOffDrag {
                hwnd,
                grab_x,
                grab_y,
                last: None,
            });
            true
        } else {
            false
        }
    }

    /// Shows or hides the vertical accent drop indicator on the tab strip (for drag-to-reattach).
    pub fn set_drop_indicator(&self, slot: Option<usize>) {
        set_drop_slot(self.hwnd, &self.inner, slot);
    }

    /// Tab count and horizontal scroll offset of the strip (to find drop slots on it).
    pub fn strip_metrics(&self) -> (usize, i32) {
        let v = self.inner.view.borrow();
        (v.titles.len(), v.scroll_x)
    }
}

impl Drop for Frame {
    fn drop(&mut self) {
        // SAFETY: only destroys the window if still alive; WM_NCDESTROY reclaims wndproc's Rc.
        unsafe {
            if IsWindow(Some(self.hwnd)).as_bool() {
                let _ = DestroyWindow(self.hwnd);
            }
        }
    }
}

pub(crate) fn window_class_name(app: AppKind) -> &'static str {
    match app {
        AppKind::Word => "OffTabFrameWord",
        AppKind::Excel => "OffTabFrameExcel",
        AppKind::PowerPoint => "OffTabFramePpt",
    }
}

/// Rejects Windows' minimized `(-32000, -32000)` sentinel and tiny non-client states while
/// accepting negative coordinates on left/top secondary monitors.
pub(crate) fn is_valid_frame_rect(r: Rect) -> bool {
    r.left > -20_000 && r.top > -20_000 && r.width() >= 200 && r.height() >= 100
}

fn cancel_tooltip(hwnd: HWND, inner: &FrameInner) {
    // SAFETY: best-effort kill of one-shot hover timer on live frame window.
    let _ = unsafe { KillTimer(Some(hwnd), TIMER_TOOLTIP) };
    inner.view.borrow_mut().tooltip_tab = None;
    inner.tooltip.borrow_mut().hide();
}

/// Shows the strip's context menu at screen point `pt`: "Tách ra" for the tab at index `tab`
/// when there is one, and "Gộp tất cả cửa sổ vào đây", enabled when the app has other groups.
/// Queues the chosen action.
/// The strip menu's commands and whether each is enabled, for a right-click on tab `tab`
/// (`None`: the empty strip) of a strip with `tab_count` tabs.
fn strip_menu_items(tab: Option<usize>, tab_count: usize, can_merge: bool) -> Vec<(u32, bool)> {
    let mut items = Vec::new();
    if tab.is_some() {
        // A lone tab already is a group of its own.
        items.push((CMD_DETACH, tab_count > 1));
    }
    items.push((CMD_MERGE_ALL, can_merge));
    items
}

fn show_strip_menu(hwnd: HWND, tab: Option<usize>, pt: POINT) {
    let (can_merge, tab_count) = get_inner(hwnd).map_or((false, 0), |inner| {
        let v = inner.view.borrow();
        (v.can_merge, v.titles.len())
    });
    let index = tab.unwrap_or(0);
    // SAFETY: creates a short-lived popup menu and destroys it immediately after.
    let Ok(menu) = (unsafe { CreatePopupMenu() }) else {
        return;
    };
    for (cmd, enabled) in strip_menu_items(tab, tab_count, can_merge) {
        let flags = if enabled {
            MF_STRING
        } else {
            MF_STRING | MF_GRAYED
        };
        // SAFETY: appends to the menu created above.
        unsafe {
            if cmd == CMD_DETACH {
                let _ = AppendMenuW(menu, flags, cmd as usize, w!("Tách ra"));
                let _ = AppendMenuW(menu, MF_SEPARATOR, 0, None);
            } else {
                let _ = AppendMenuW(menu, flags, cmd as usize, w!("Gộp tất cả cửa sổ vào đây"));
            }
        }
    }
    // Required by Win32 so clicking outside the popup menu dismisses it.
    // SAFETY: foreground switch to this thread's own window.
    let _ = unsafe { SetForegroundWindow(hwnd) };
    // SAFETY: modal menu on a live menu and owner window.
    let chosen = unsafe {
        TrackPopupMenu(
            menu,
            TPM_RIGHTBUTTON | TPM_RETURNCMD | TPM_NONOTIFY,
            pt.x,
            pt.y,
            Some(0),
            hwnd,
            None,
        )
    };
    // SAFETY: destroys the menu created above.
    let _ = unsafe { DestroyMenu(menu) };
    // The menu needed the strip in front; hand the keyboard back to the Office document so
    // the strip does not stay its thread's active window.
    let active_doc = get_inner(hwnd).and_then(|i| i.view.borrow().active_doc);
    if let Some(doc) = active_doc {
        // SAFETY: read-only queries plus a foreground switch this thread owns.
        unsafe {
            if GetForegroundWindow() == hwnd && IsWindow(Some(doc)).as_bool() {
                let _ = SetForegroundWindow(doc);
            }
        }
    }
    if let Some(fmsg) = menu_cmd_to_msg(chosen.0 as u32, index) {
        if let Some(inner) = get_inner(hwnd) {
            inner.queue.borrow_mut().push_back(fmsg);
        }
    }
}

pub(crate) fn menu_cmd_to_msg(cmd: u32, index: usize) -> Option<FrameMsg> {
    match cmd {
        CMD_DETACH => Some(FrameMsg::Detach(index)),
        CMD_MERGE_ALL => Some(FrameMsg::MergeAll),
        _ => None,
    }
}

/// Strip clicks whose action does not itself hand the foreground to an Office window (a tab
/// click activates its document, `—`/`□` handle focus themselves). For these, the foreground
/// goes back to the document on button-up, so the keyboard never stays on the strip and a
/// click coming from another app brings this Office group forward.
pub(crate) fn needs_refocus_after_click(hit: Hit) -> bool {
    matches!(
        hit,
        Hit::NewTab | Hit::TabClose(_) | Hit::ScrollLeft | Hit::ScrollRight
    )
}

/// All frames share the host UI thread, so a mouse capture left behind on one frame (its
/// button-up lost) silently routes the NEXT click over ANY frame to it: clicking Excel's "+"
/// then opened a Word document. A button-down never legitimately arrives for a point outside
/// this frame, so when it does, drop the stale capture and hand the click to the frame that
/// is really under the cursor. Returns `true` when the message was not for this frame.
fn reroute_stray_click(hwnd: HWND, msg: u32, wparam: WPARAM) -> bool {
    let mut pt = POINT::default();
    // SAFETY: read-only cursor, hit-test and class queries on live handles.
    unsafe {
        if GetCursorPos(&mut pt).is_err() {
            return false;
        }
        let under = WindowFromPoint(pt);
        if under.0.is_null() {
            return false;
        }
        let root = GetAncestor(under, GA_ROOT);
        if root.0.is_null() || root == hwnd {
            return false;
        }
        // Only another frame can receive our click this way; anything else (tooltip, Office)
        // is left to the normal path.
        let mut buf = [0u16; 64];
        let len = GetClassNameW(root, &mut buf) as usize;
        if !String::from_utf16_lossy(&buf[..len]).starts_with("OffTabFrame") {
            return false;
        }
        if GetCapture() == hwnd {
            let _ = ReleaseCapture();
        }
        if ScreenToClient(root, &mut pt).as_bool() {
            let lp = ((pt.y as u16 as isize) << 16) | (pt.x as u16 as isize);
            let _ = SendMessageW(root, msg, Some(wparam), Some(LPARAM(lp)));
        }
    }
    true
}

/// Last foreground window owned by another process (Office, or whatever app the user was in).
static LAST_EXTERNAL_FG: AtomicIsize = AtomicIsize::new(0);

fn is_own_process(hwnd: HWND) -> bool {
    let mut pid = 0u32;
    // SAFETY: read-only PID lookup on a window handle.
    unsafe { GetWindowThreadProcessId(hwnd, Some(&mut pid)) };
    pid != 0 && pid == std::process::id()
}

/// Records every foreground change (fed from the `EVENT_SYSTEM_FOREGROUND` hook) so a strip
/// click can tell which window the user was really in.
pub fn note_foreground(hwnd: HWND) {
    if !hwnd.0.is_null() && !is_own_process(hwnd) {
        LAST_EXTERNAL_FG.store(hwnd.0 as isize, Ordering::Relaxed);
    }
}

/// The window the user was in when they clicked the strip. Inside a click on a window of a
/// background thread, Windows has already handed the foreground queue to this thread (with
/// no active window yet), so `GetForegroundWindow()` returns NULL there; fall back to the
/// last foreground window seen from another process.
fn click_foreground() -> HWND {
    // SAFETY: read-only foreground window query.
    let fg = unsafe { GetForegroundWindow() };
    if fg.0.is_null() || is_own_process(fg) {
        HWND(LAST_EXTERNAL_FG.load(Ordering::Relaxed) as *mut c_void)
    } else {
        fg
    }
}

fn same_process(a: HWND, b: HWND) -> bool {
    if a.0.is_null() || b.0.is_null() {
        return false;
    }
    let mut pa = 0u32;
    let mut pb = 0u32;
    // SAFETY: read-only PID lookups on window handles.
    unsafe {
        GetWindowThreadProcessId(a, Some(&mut pa));
        GetWindowThreadProcessId(b, Some(&mut pb));
    }
    pa != 0 && pa == pb
}

pub(crate) fn hit_to_msg(hit: Hit, middle_button: bool) -> Option<FrameMsg> {
    if middle_button {
        return match hit {
            Hit::Tab(i) | Hit::TabClose(i) => Some(FrameMsg::CloseTab(i)),
            _ => None,
        };
    }
    match hit {
        Hit::Tab(i) => Some(FrameMsg::SelectTab(i)),
        Hit::TabClose(i) => Some(FrameMsg::CloseTab(i)),
        Hit::NewTab => Some(FrameMsg::NewTab),
        Hit::Minimize => Some(FrameMsg::Minimize),
        Hit::Maximize => Some(FrameMsg::ToggleMaximize),
        Hit::CloseGroup => Some(FrameMsg::CloseGroup),
        Hit::ScrollLeft | Hit::ScrollRight | Hit::Caption | Hit::Nothing => None,
    }
}

fn register_class(app: AppKind) -> windows::core::Result<()> {
    static WORD_ONCE: Once = Once::new();
    static EXCEL_ONCE: Once = Once::new();
    static PPT_ONCE: Once = Once::new();

    let once = match app {
        AppKind::Word => &WORD_ONCE,
        AppKind::Excel => &EXCEL_ONCE,
        AppKind::PowerPoint => &PPT_ONCE,
    };

    let mut reg_err: Option<windows::core::Error> = None;
    once.call_once(|| {
        let class_wide = to_wide(window_class_name(app));
        // SAFETY: registering a process-wide window class once per AppKind.
        let res = unsafe {
            let hinstance = match GetModuleHandleW(None) {
                Ok(h) => h,
                Err(e) => {
                    reg_err = Some(e);
                    return;
                }
            };
            let cursor = LoadCursorW(None, IDC_ARROW).unwrap_or_default();
            let wc = WNDCLASSEXW {
                cbSize: std::mem::size_of::<WNDCLASSEXW>() as u32,
                style: CS_HREDRAW | CS_VREDRAW | CS_DBLCLKS,
                lpfnWndProc: Some(wndproc),
                hInstance: hinstance.into(),
                hCursor: cursor,
                hbrBackground: HBRUSH(std::ptr::null_mut()),
                lpszClassName: PCWSTR(class_wide.as_ptr()),
                ..Default::default()
            };
            if RegisterClassExW(&wc) == 0 {
                Err(windows::core::Error::from_thread())
            } else {
                Ok(())
            }
        };
        if let Err(e) = res {
            reg_err = Some(e);
        }
    });

    match reg_err {
        Some(e) => Err(e),
        None => Ok(()),
    }
}

fn window_dpi(hwnd: HWND) -> u32 {
    // SAFETY: read-only DPI query; returns 0 on error.
    let dpi = unsafe { GetDpiForWindow(hwnd) };
    if dpi == 0 {
        96
    } else {
        dpi
    }
}

/// Outer size of `hwnd` (including a maximized frame's off-screen edges).
fn window_size(hwnd: HWND) -> Option<(i32, i32)> {
    let mut rc = RECT::default();
    // SAFETY: valid out-pointer for a read-only query on a window handle.
    unsafe { GetWindowRect(hwnd, &mut rc) }.ok()?;
    Some((rc.right - rc.left, rc.bottom - rc.top))
}

fn client_size(hwnd: HWND) -> (i32, i32) {
    let mut rc = RECT::default();
    // SAFETY: valid out-pointer.
    if unsafe { GetClientRect(hwnd, &mut rc) }.is_ok() {
        (rc.right - rc.left, rc.bottom - rc.top)
    } else {
        (0, 0)
    }
}

/// Screen-space bounds of the frame's client area. Because `WM_NCCALCSIZE` makes the
/// client area cover the entire window when normal and `mi.rcWork` when maximized, this
/// is exact in both states (avoiding Windows' 8px hidden maximized border inflation).
/// The cursor's screen position, or client point `(x, y)` of `hwnd` mapped to the screen
/// when the cursor position cannot be read.
fn cursor_screen(hwnd: HWND, x: i32, y: i32) -> (i32, i32) {
    let mut pt = POINT { x, y };
    // SAFETY: plain cursor query; the fallback maps a point of this live window.
    unsafe {
        if GetCursorPos(&mut pt).is_err() {
            pt = POINT { x, y };
            let _ = ClientToScreen(hwnd, &mut pt);
        }
    }
    (pt.x, pt.y)
}

pub(crate) fn client_rect_screen(hwnd: HWND) -> Option<Rect> {
    let mut rc = RECT::default();
    // SAFETY: valid out-pointer for this live frame handle.
    unsafe { GetClientRect(hwnd, &mut rc) }.ok()?;
    let mut tl = POINT {
        x: rc.left,
        y: rc.top,
    };
    let mut br = POINT {
        x: rc.right,
        y: rc.bottom,
    };
    // SAFETY: converts client-space corners to screen coordinates.
    if !unsafe { ClientToScreen(hwnd, &mut tl).as_bool() }
        || !unsafe { ClientToScreen(hwnd, &mut br).as_bool() }
    {
        return None;
    }
    Some(Rect {
        left: tl.x,
        top: tl.y,
        right: br.x,
        bottom: br.y,
    })
}

/// Maximized frames sit 100% edge-to-edge (`0px` border). Restored frames use
/// `FRAME_BORDER_DIP` on left/right/bottom (none: the document's own resize frame does that job).
fn frame_border_px(hwnd: HWND, hollow_body: bool, dpi: u32) -> i32 {
    if !hollow_body || unsafe { IsZoomed(hwnd).as_bool() } {
        0
    } else {
        layout::scale(layout::FRAME_BORDER_DIP, dpi)
    }
}

/// Invalidates the full frame when restored (so side/bottom resize borders repaint cleanly),
/// or strictly the top strip when maximized.
fn invalidate_frame(hwnd: HWND, hollow_body: bool) {
    if hollow_body && !unsafe { IsZoomed(hwnd).as_bool() } {
        let _ = unsafe { InvalidateRect(Some(hwnd), None, false) };
    } else {
        invalidate_strip(hwnd, hollow_body);
    }
}

/// Starts (or keeps running) the sliding-tab animation timer of `hwnd`.
fn start_slide_timer(hwnd: HWND, inner: &FrameInner) {
    let mut v = inner.view.borrow_mut();
    if v.slide_tick.is_none() {
        v.slide_tick = Some(Instant::now());
        // SAFETY: periodic animation timer on this live frame; killed once tabs settle.
        let _ = unsafe { SetTimer(Some(hwnd), TIMER_SLIDE, SLIDE_FRAME_MS, None) };
    }
}

/// Moves strip position `from` to `to` in the view (titles, states, previews, active).
fn reorder_view(view: &mut ViewState, from: usize, to: usize) {
    let len = view.titles.len();
    if from >= len || to >= len || from == to {
        return;
    }
    fn shift<T>(v: &mut Vec<T>, from: usize, to: usize) {
        if from < v.len() && to < v.len() {
            let item = v.remove(from);
            v.insert(to, item);
        }
    }
    shift(&mut view.titles, from, to);
    shift(&mut view.previews, from, to);
    view.active = view.active.map(|a| moved_index(a, from, to));
}

/// Where position `i` ends up after the item at `from` moved to `to`.
fn moved_index(i: usize, from: usize, to: usize) -> usize {
    if i == from {
        to
    } else if from < to && i > from && i <= to {
        i - 1
    } else if to < from && i >= to && i < from {
        i + 1
    } else {
        i
    }
}

fn invalidate_strip(hwnd: HWND, hollow_body: bool) {
    if !hollow_body {
        let _ = unsafe { InvalidateRect(Some(hwnd), None, false) };
        return;
    }
    let (w, h) = client_size(hwnd);
    if w <= 0 || h <= 0 {
        return;
    }
    let strip_h = layout::scale(layout::STRIP_HEIGHT_DIP, window_dpi(hwnd)).min(h);
    let rc = RECT {
        left: 0,
        top: 0,
        right: w,
        bottom: strip_h,
    };
    // SAFETY: live window handle; invalidating only the strip avoids touching borders unnecessarily.
    let _ = unsafe { InvalidateRect(Some(hwnd), Some(&rc), false) };
}

/// Carves a hollow cutout below the tab strip via `SetWindowRgn` so `Frame` can NEVER
/// cover the Office document window underneath — even when `Frame` is foreground or maximized.
fn update_window_region(hwnd: HWND, inner: &FrameInner) {
    if !inner.hollow_body {
        return;
    }
    if unsafe { IsIconic(hwnd).as_bool() } {
        return;
    }
    let mut win_rc = RECT::default();
    if unsafe { GetWindowRect(hwnd, &mut win_rc) }.is_err() {
        return;
    }
    let Some(client) = client_rect_screen(hwnd) else {
        return;
    };
    let w = client.width();
    let h = client.height();
    if w <= 0 || h <= 0 {
        return;
    }
    let dx = client.left - win_rc.left;
    let dy = client.top - win_rc.top;
    let dpi = window_dpi(hwnd);
    let strip_h = layout::scale(layout::STRIP_HEIGHT_DIP, dpi).min(h);
    let border_px = frame_border_px(hwnd, true, dpi);
    let key = (dx, dy, w, h, strip_h, border_px);

    {
        let mut view = inner.view.borrow_mut();
        if view.last_rgn_key == Some(key) {
            return;
        }
        view.last_rgn_key = Some(key);
    }

    // SAFETY: creating GDI regions for this live frame; Windows takes ownership on SetWindowRgn != 0.
    unsafe {
        let rgn = if border_px == 0 || h <= strip_h + border_px {
            CreateRectRgn(dx, dy, dx + w, dy + strip_h)
        } else {
            let outer = CreateRectRgn(dx, dy, dx + w, dy + h);
            let hole_left = dx + border_px;
            let hole_top = dy + strip_h;
            let hole_right = (dx + w - border_px).max(hole_left);
            let hole_bottom = (dy + h - border_px).max(hole_top);
            let hole = CreateRectRgn(hole_left, hole_top, hole_right, hole_bottom);
            let _ = CombineRgn(Some(outer), Some(outer), Some(hole), RGN_DIFF);
            let _ = DeleteObject(hole.into());
            outer
        };
        if SetWindowRgn(hwnd, Some(rgn), true) == 0 {
            let _ = DeleteObject(rgn.into());
        }
    }
}

fn hide_inactive_docs(view: &ViewState) {
    for &h in &view.attached_docs {
        if Some(h) == view.active_doc {
            continue;
        }
        // SAFETY: temporarily hide non-iconic inactive tabs ONLY during an active
        // interactive drag/resize (`WM_ENTERSIZEMOVE` -> `WM_EXITSIZEMOVE`) so they
        // never peek out or lag; `WM_EXITSIZEMOVE` immediately re-shows them behind
        // `Frame` at the new `doc_rect` (they already carry `WS_EX_TOOLWINDOW`).
        unsafe {
            if IsWindow(Some(h)).as_bool()
                && IsWindowVisible(h).as_bool()
                && !IsIconic(h).as_bool()
                && !crate::cloak::is_cloaked(h)
            {
                crate::win::window::hide_window_async(h);
            }
        }
    }
}

fn sync_active_doc_for(
    frame_hwnd: HWND,
    inner: &FrameInner,
    dpi_override: Option<u32>,
    force: bool,
) {
    // SAFETY: skip positioning when the frame is minimized (rect is off-screen).
    if unsafe { IsIconic(frame_hwnd).as_bool() } {
        return;
    }
    let doc = {
        let v = inner.view.borrow();
        if v.suppress_doc_sync {
            return;
        }
        v.active_doc
    };
    let Some(doc) = doc else {
        return;
    };
    // SAFETY: skip if the Office window has already closed.
    if !unsafe { IsWindow(Some(doc)).as_bool() } {
        return;
    }
    let Some(frame_rect) = client_rect_screen(frame_hwnd) else {
        return;
    };
    if !is_valid_frame_rect(frame_rect) {
        return;
    }
    let dpi = dpi_override.unwrap_or_else(|| window_dpi(frame_hwnd));
    let border_px = frame_border_px(frame_hwnd, inner.hollow_body, dpi);
    let doc_rect = layout::document_rect_with_border(frame_rect, dpi, border_px);
    let doc_raw = doc.0 as isize;
    {
        let mut view = inner.view.borrow_mut();
        if !force && view.last_doc_rect == Some((doc_raw, doc_rect)) {
            return;
        }
        view.last_doc_rect = Some((doc_raw, doc_rect));
    }
    // `doc_rect` is what the user should see; the window itself also spans Office's
    // invisible resize borders around it.
    let win_rect = crate::win::window::doc_window_rect(doc, doc_rect);
    // Asynchronous cross-process move/resize (SWP_ASYNCWINDOWPOS | SWP_NOZORDER) keeps
    // the tab strip silky smooth during drag/resize without stalling on Office's UI thread.
    // SAFETY: live Office window handle; no SetParent/owner/AttachThreadInput.
    let _ = unsafe {
        SetWindowPos(
            doc,
            None,
            win_rect.left,
            win_rect.top,
            win_rect.width().max(1),
            win_rect.height().max(1),
            SWP_NOZORDER | SWP_NOACTIVATE | SWP_ASYNCWINDOWPOS,
        )
    };
    // Keep cloaked inactive tabs sized to the new document rect (once the drag ends), so
    // uncloaking them later shows an already re-laid-out window instead of a resize repaint.
    let cloaked_docs: Vec<HWND> = {
        let v = inner.view.borrow();
        if v.in_size_move {
            Vec::new()
        } else {
            v.attached_docs
                .iter()
                .copied()
                .filter(|&h| h != doc && crate::cloak::is_cloaked(h))
                .collect()
        }
    };
    for h in cloaked_docs {
        crate::win::window::set_rect_async(h, crate::win::window::doc_window_rect(h, doc_rect));
    }
}

fn lparam_xy(lparam: LPARAM) -> (i32, i32) {
    let x = (lparam.0 & 0xFFFF) as i16 as i32;
    let y = ((lparam.0 >> 16) & 0xFFFF) as i16 as i32;
    (x, y)
}

fn to_wide(s: &str) -> Vec<u16> {
    s.encode_utf16().chain(std::iter::once(0)).collect()
}

fn set_drop_slot(hwnd: HWND, inner: &FrameInner, slot: Option<usize>) {
    let changed = {
        let mut v = inner.view.borrow_mut();
        if v.drop_indicator == slot {
            false
        } else {
            v.drop_indicator = slot;
            true
        }
    };
    if changed {
        invalidate_strip(hwnd, inner.hollow_body);
    }
}

/// `other` when it is another strip of the same app as `hwnd`, made on this thread.
fn peer_frame<'a>(hwnd: HWND, other: HWND) -> Option<&'a FrameInner> {
    if other == hwnd || other.0.is_null() {
        return None;
    }
    // SAFETY: read-only thread query on a window handle; a dead handle yields 0.
    let thread = unsafe { GetWindowThreadProcessId(other, None) };
    // SAFETY: plain thread id query.
    if thread != unsafe { GetCurrentThreadId() } {
        return None;
    }
    let class = crate::win::window::window_class(other)?;
    if Some(class) != crate::win::window::window_class(hwnd) {
        return None;
    }
    get_inner(other)
}

/// Strip `hwnd` is being moved by its empty area (Windows' move loop), the cursor at
/// `(x, y)`: another strip of the app under the cursor shows where the whole group would
/// land, raised above this group to stay in sight. The host's loop is blocked meanwhile, so
/// the moving strip does this itself.
fn group_move_step(hwnd: HWND, inner: &FrameInner, x: i32, y: i32) {
    use crate::win::window::{
        higher_in_zorder, is_drop_target_visible_under, next_in_zorder, place_above, place_behind,
    };
    let (current, own_doc) = {
        let v = inner.view.borrow();
        (v.group_drop, v.active_doc)
    };
    let current = current.filter(|&t| peer_frame(hwnd, t).is_some());
    // The raised strip first, then the others nearest below this one.
    let mut candidates: Vec<HWND> = current.into_iter().collect();
    let mut cur = hwnd;
    for _ in 0..1024 {
        cur = next_in_zorder(cur);
        if cur.0.is_null() {
            break;
        }
        if Some(cur) != current && peer_frame(hwnd, cur).is_some() {
            candidates.push(cur);
        }
    }
    let strips: Vec<(HWND, Rect, usize, i32)> = candidates
        .into_iter()
        .filter_map(|h| {
            let other = peer_frame(hwnd, h)?;
            let v = other.view.borrow();
            // SAFETY: read-only state queries on a live window of this thread.
            let shown = unsafe { IsWindowVisible(h).as_bool() && !IsIconic(h).as_bool() };
            if v.was_minimized || !shown {
                return None;
            }
            Some((h, client_rect_screen(h)?, v.titles.len(), v.scroll_x))
        })
        .collect();
    let target = layout::drop_target(&strips, hwnd, x, y, window_dpi(hwnd)).filter(|&(t, _)| {
        Some(t) == current || {
            let doc = peer_frame(hwnd, t).and_then(|o| o.view.borrow().active_doc);
            is_drop_target_visible_under(hwnd, t, doc, x, y)
        }
    });
    let new = target.map(|(t, _)| t);
    inner.view.borrow_mut().group_drop = new;
    if current != new {
        if let Some(old) = current {
            if let Some(o) = peer_frame(hwnd, old) {
                set_drop_slot(old, o, None);
                let doc = o.view.borrow().active_doc;
                if let Some(doc) = doc {
                    place_behind(old, doc);
                }
            }
        }
    }
    if let Some((t, slot)) = target {
        if let Some(o) = peer_frame(hwnd, t) {
            set_drop_slot(t, o, Some(slot));
        }
        if current != new {
            place_above(t, own_doc.map_or(hwnd, |d| higher_in_zorder(hwnd, d)));
        }
    }
}

/// Like Chrome, the only tab of a strip carries its window as soon as it is dragged past
/// `threshold` either way (`dx`, `dy`: cursor travel since the press). A strip of several tabs
/// instead reorders sideways and tears the tab off when pulled out of the strip.
fn lone_tab_carries_window(tab_count: usize, dx: i32, dy: i32, threshold: i32) -> bool {
    tab_count == 1 && (dx.abs() >= threshold || dy.abs() >= threshold)
}

/// Hands a lone tab's drag to Windows' own move loop, as if the strip's empty area had been
/// pressed at client point `(x, y)`: the group moves smoothly, snaps, and can drop on another
/// strip (`WM_MOVING`), exactly like a drag by the empty area.
fn hand_to_move_loop(hwnd: HWND, x: i32, y: i32) {
    let (sx, sy) = cursor_screen(hwnd, x, y);
    let point = ((sy as u16 as u32) << 16) | (sx as u16 as u32);
    // SAFETY: releases this window's own capture, then posts a plain caption press to it. The
    // post (not a send) lets this `WM_MOUSEMOVE` return before the modal move loop starts;
    // the loop ends at once if the button is already up.
    unsafe {
        let _ = ReleaseCapture();
        let _ = PostMessageW(
            Some(hwnd),
            WM_NCLBUTTONDOWN,
            WPARAM(HTCAPTION as usize),
            LPARAM(point as i32 as isize),
        );
    }
}

/// Strip `hwnd` starts moving (Windows' move loop): like Chrome, its group comes to the front,
/// strip right above its document. A strip click never activates it (`WS_EX_NOACTIVATE`), so
/// without this a group behind others would be dragged around under them.
fn raise_group_for_move(hwnd: HWND, inner: &FrameInner) {
    let doc = inner.view.borrow().active_doc;
    let top = doc.unwrap_or(hwnd);
    // SAFETY: pure z-order change on a live window; no move, resize or activation.
    let _ = unsafe {
        SetWindowPos(
            top,
            Some(HWND_TOP),
            0,
            0,
            0,
            0,
            SWP_NOMOVE | SWP_NOSIZE | SWP_NOACTIVATE,
        )
    };
    if top != hwnd {
        crate::win::window::place_above(hwnd, top);
    }
}

/// `WM_NCACTIVATE`'s lParam that makes DefWindowProc change the activation state without
/// repainting the (classic) non-client frame.
fn nc_activate_lparam() -> LPARAM {
    LPARAM(-1)
}

/// The empty strip of `hwnd` was pressed: like Chrome, its group comes to the front right
/// away, before (and whether or not) the user moves it.
fn caption_pressed(hwnd: HWND, inner: &FrameInner) {
    inner.view.borrow_mut().caption_click_pending = true;
    raise_group_for_move(hwnd, inner);
}

/// The press on the empty strip is over. Without a move (Windows hands the foreground back to
/// the window the user was in), the group's document takes the focus, so the group stays in
/// front instead of the previously focused group's strip being glued back over it.
fn caption_released(inner: &FrameInner) {
    let (pending, active) = {
        let mut view = inner.view.borrow_mut();
        (std::mem::take(&mut view.caption_click_pending), view.active)
    };
    if let (true, Some(index)) = (pending, active) {
        inner
            .queue
            .borrow_mut()
            .push_back(FrameMsg::SelectTab(index));
    }
}

/// Strip `hwnd`'s move by its empty area ended (`cancelled`: by Esc, back where it began).
/// Let go on another strip, it asks the host to fold the whole group in there.
fn group_move_end(hwnd: HWND, inner: &FrameInner, cancelled: bool) {
    let target = {
        let mut view = inner.view.borrow_mut();
        view.caption_click_pending = false;
        view.group_drop.take()
    };
    let Some(t) = target else {
        // Moved somewhere: like Chrome, the group's document takes the focus.
        let active = inner.view.borrow().active;
        if let (false, Some(index)) = (cancelled, active) {
            inner
                .queue
                .borrow_mut()
                .push_back(FrameMsg::SelectTab(index));
        }
        return;
    };
    let Some(o) = peer_frame(hwnd, t) else {
        return;
    };
    let slot = o.view.borrow().drop_indicator;
    set_drop_slot(t, o, None);
    match slot {
        Some(slot) if !cancelled => {
            inner
                .queue
                .borrow_mut()
                .push_back(FrameMsg::DropGroupOn { target: t, slot });
        }
        _ => {
            let doc = o.view.borrow().active_doc;
            if let Some(doc) = doc {
                crate::win::window::place_behind(t, doc);
            }
        }
    }
}

fn get_inner<'a>(hwnd: HWND) -> Option<&'a FrameInner> {
    // SAFETY: pointer was stored via `Rc::into_raw` in WM_NCCREATE and cleared in WM_NCDESTROY.
    let ptr = unsafe { GetWindowLongPtrW(hwnd, GWLP_USERDATA) } as usize as *const FrameInner;
    if ptr.is_null() {
        None
    } else {
        // SAFETY: `FrameInner` stays alive until WM_NCDESTROY reclaims the raw Rc.
        Some(unsafe { &*ptr })
    }
}

unsafe extern "system" fn wndproc(hwnd: HWND, msg: u32, wparam: WPARAM, lparam: LPARAM) -> LRESULT {
    match msg {
        WM_NCCREATE => {
            // SAFETY: lparam points to CREATESTRUCTW during WM_NCCREATE.
            let cs = unsafe { &*(lparam.0 as *const CREATESTRUCTW) };
            // SAFETY: store raw Rc pointer into GWLP_USERDATA (`as usize as _` works on x64 and i686).
            unsafe { SetWindowLongPtrW(hwnd, GWLP_USERDATA, cs.lpCreateParams as usize as _) };
            unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
        }

        WM_NCCALCSIZE => {
            if wparam.0 != 0 {
                // SAFETY: lparam points to NCCALCSIZE_PARAMS when wparam is TRUE.
                let params = unsafe { &mut *(lparam.0 as *mut NCCALCSIZE_PARAMS) };
                // When maximized, Windows inflates the frame past monitor edges by the hidden
                // resize border; clamp rgrc[0] to the monitor's work area so the strip isn't clipped.
                if unsafe { IsZoomed(hwnd).as_bool() } {
                    let monitor = unsafe { MonitorFromWindow(hwnd, MONITOR_DEFAULTTONEAREST) };
                    let mut mi = MONITORINFO {
                        cbSize: std::mem::size_of::<MONITORINFO>() as u32,
                        ..Default::default()
                    };
                    if unsafe { GetMonitorInfoW(monitor, &mut mi).as_bool() } {
                        params.rgrc[0] = mi.rcWork;
                    }
                }
            }
            LRESULT(0)
        }

        WM_NCHITTEST => {
            let (tab_count, scroll_x) = get_inner(hwnd)
                .map(|inner| {
                    let v = inner.view.borrow();
                    (v.titles.len(), v.scroll_x)
                })
                .unwrap_or((0, 0));
            let (sx, sy) = lparam_xy(lparam);
            let dpi = window_dpi(hwnd);
            crate::nonclient::hit_test_nc(hwnd, POINT { x: sx, y: sy }, dpi, tab_count, scroll_x)
        }

        WM_NCLBUTTONDBLCLK => {
            if wparam.0 as u32 == HTCAPTION {
                if let Some(inner) = get_inner(hwnd) {
                    inner.queue.borrow_mut().push_back(FrameMsg::ToggleMaximize);
                }
                return LRESULT(0);
            }
            unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
        }

        WM_NCLBUTTONDOWN => {
            let ht = wparam.0 as u32;
            let fmsg = match ht {
                HTMINBUTTON => Some(FrameMsg::Minimize),
                HTMAXBUTTON => Some(FrameMsg::ToggleMaximize),
                HTCLOSE => Some(FrameMsg::CloseGroup),
                _ => None,
            };
            if let Some(fmsg) = fmsg {
                if let Some(inner) = get_inner(hwnd) {
                    inner.queue.borrow_mut().push_back(fmsg);
                }
                // Do not forward HT*BUTTON clicks to DefWindowProcW, which would paint classic
                // Win95/Aero ghost buttons over the Direct2D strip.
                return LRESULT(0);
            }
            let caption = ht == HTCAPTION;
            if caption {
                if let Some(inner) = get_inner(hwnd) {
                    caption_pressed(hwnd, inner);
                }
            }
            // On HTCAPTION this runs Windows' move loop and returns once the button is up.
            let result = unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) };
            if caption {
                if let Some(inner) = get_inner(hwnd) {
                    caption_released(inner);
                }
            }
            result
        }

        WM_NCMOUSEMOVE => {
            let mut should_redraw = false;
            let mut need_track = false;
            let mut hollow_body = false;
            if let Some(inner) = get_inner(hwnd) {
                cancel_tooltip(hwnd, inner);
                hollow_body = inner.hollow_body;
                let (sx, sy) = lparam_xy(lparam);
                let mut pt = POINT { x: sx, y: sy };
                let _ = unsafe { ScreenToClient(hwnd, &mut pt) };
                let (w, _) = client_size(hwnd);
                let dpi = window_dpi(hwnd);
                let mut view = inner.view.borrow_mut();
                let hit =
                    layout::hit_test_scrolled(w, view.titles.len(), dpi, view.scroll_x, pt.x, pt.y);
                if view.hover != hit {
                    view.hover = hit;
                    should_redraw = true;
                }
                if !view.tracking_nc_leave {
                    view.tracking_nc_leave = true;
                    need_track = true;
                }
            }
            if need_track {
                let mut tme = TRACKMOUSEEVENT {
                    cbSize: std::mem::size_of::<TRACKMOUSEEVENT>() as u32,
                    dwFlags: TME_LEAVE | TME_NONCLIENT,
                    hwndTrack: hwnd,
                    dwHoverTime: 0,
                };
                let _ = unsafe { TrackMouseEvent(&mut tme) };
            }
            if should_redraw {
                invalidate_strip(hwnd, hollow_body);
            }
            // Forward to DefWindowProcW so Windows 11 Snap Layouts hover on HTMAXBUTTON works.
            unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
        }

        WM_NCMOUSELEAVE => {
            let mut should_redraw = false;
            let mut hollow_body = false;
            if let Some(inner) = get_inner(hwnd) {
                hollow_body = inner.hollow_body;
                let mut view = inner.view.borrow_mut();
                view.tracking_nc_leave = false;
                if matches!(view.hover, Hit::Minimize | Hit::Maximize | Hit::CloseGroup) {
                    view.hover = Hit::Nothing;
                    should_redraw = true;
                }
            }
            if should_redraw {
                invalidate_strip(hwnd, hollow_body);
            }
            LRESULT(0)
        }

        WM_ACTIVATE => {
            // SAFETY: read-only foreground query for the diagnostic trace.
            let fg = unsafe { GetForegroundWindow() };
            crate::trace::log(format_args!(
                "WM_ACTIVATE frame={:?} state={} other={:?} fg={:?}",
                hwnd.0,
                wparam.0 & 0xFFFF,
                lparam.0,
                fg.0
            ));
            unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
        }

        WM_NCACTIVATE => {
            // The strip has no non-client area, but its window region keeps DWM from drawing a
            // frame, so DefWindowProc paints the classic resize frame itself on every activation
            // change, right over the strip's edges (a white ring after a click or a resize).
            // lParam -1: update the activation state without repainting any frame.
            unsafe { DefWindowProcW(hwnd, msg, wparam, nc_activate_lparam()) }
        }

        WM_ERASEBKGND => LRESULT(1),

        WM_PAINT => {
            let mut ps = PAINTSTRUCT::default();
            // SAFETY: balanced BeginPaint/EndPaint pair.
            let hdc = unsafe { BeginPaint(hwnd, &mut ps) };
            if let Some(inner) = get_inner(hwnd) {
                let size = client_size(hwnd);
                let dpi = window_dpi(hwnd);
                let maximized = unsafe { IsZoomed(hwnd).as_bool() };
                let border_px = frame_border_px(hwnd, inner.hollow_body, dpi);
                let v = inner.view.borrow();
                if let Some(renderer) = inner.renderer.borrow_mut().as_mut() {
                    renderer.set_hover(v.hover);
                    renderer.set_drop_indicator(v.drop_indicator);
                    renderer.set_slide(v.slide.offsets_px(), v.raised);
                    renderer.draw(
                        hdc,
                        &v.titles,
                        v.active,
                        v.scroll_x,
                        dpi,
                        size,
                        border_px,
                        inner.hollow_body,
                        maximized,
                    );
                }
            }
            let _ = unsafe { EndPaint(hwnd, &ps) };
            LRESULT(0)
        }

        WM_SETTINGCHANGE => {
            if let Some(inner) = get_inner(hwnd) {
                if let Some(renderer) = inner.renderer.borrow_mut().as_mut() {
                    let before = renderer.theme();
                    renderer.refresh_theme();
                    if renderer.theme() != before {
                        crate::trace::log(format_args!(
                            "frame {:?} theme {before:?} -> {:?} (maximized: {})",
                            hwnd.0,
                            renderer.theme(),
                            unsafe { IsZoomed(hwnd).as_bool() }
                        ));
                    }
                }
                invalidate_frame(hwnd, inner.hollow_body);
            }
            // A docked app bar appeared, quit or resized (taskbar, a top bar…): the maximized
            // client area is the work area, so recompute it, or the strip ends up under the bar.
            const SPI_SETWORKAREA: usize = 0x002F;
            // SAFETY: read-only state queries, then a frame-only recompute of this live window.
            unsafe {
                if wparam.0 == SPI_SETWORKAREA
                    && IsZoomed(hwnd).as_bool()
                    && !IsIconic(hwnd).as_bool()
                {
                    crate::trace::log(format_args!("work area changed: refit {:?}", hwnd.0));
                    let _ = SetWindowPos(
                        hwnd,
                        None,
                        0,
                        0,
                        0,
                        0,
                        SWP_NOMOVE | SWP_NOSIZE | SWP_NOZORDER | SWP_NOACTIVATE | SWP_FRAMECHANGED,
                    );
                }
            }
            unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
        }

        WM_ENTERSIZEMOVE => {
            if let Some(inner) = get_inner(hwnd) {
                cancel_tooltip(hwnd, inner);
                {
                    let mut view = inner.view.borrow_mut();
                    view.in_size_move = true;
                    view.group_drop = None;
                    hide_inactive_docs(&view);
                }
                raise_group_for_move(hwnd, inner);
            }
            LRESULT(0)
        }

        WM_MOVING => {
            if let Some(inner) = get_inner(hwnd) {
                let moving = inner.view.borrow().in_size_move;
                if moving {
                    if let Some((x, y)) = crate::win::window::cursor_pos() {
                        group_move_step(hwnd, inner, x, y);
                    }
                }
            }
            unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
        }

        WM_EXITSIZEMOVE => {
            if let Some(inner) = get_inner(hwnd) {
                // SAFETY: plain key state query. Esc ends Windows' move loop with the strip put
                // back where it began.
                let cancelled = unsafe { GetAsyncKeyState(VK_ESCAPE.0 as i32) } < 0;
                group_move_end(hwnd, inner, cancelled);
                {
                    let mut view = inner.view.borrow_mut();
                    view.in_size_move = false;
                    view.last_doc_rect = None;
                }
                update_window_region(hwnd, inner);
                sync_active_doc_for(hwnd, inner, None, true);
                invalidate_frame(hwnd, inner.hollow_body);
            }
            LRESULT(0)
        }

        WM_SIZE => {
            let kind = wparam.0 as u32;
            if let Some(inner) = get_inner(hwnd) {
                cancel_tooltip(hwnd, inner);
                if kind == SIZE_MINIMIZED {
                    let docs: Vec<HWND> = {
                        let mut v = inner.view.borrow_mut();
                        v.was_minimized = true;
                        let mut list = v.attached_docs.clone();
                        if let Some(active) = v.active_doc {
                            if !list.contains(&active) {
                                list.push(active);
                            }
                        }
                        list
                    };
                    for doc in docs {
                        unsafe {
                            if IsWindow(Some(doc)).as_bool()
                                && IsWindowVisible(doc).as_bool()
                                && !crate::cloak::is_cloaked(doc)
                            {
                                crate::win::window::hide_window_async(doc);
                            }
                        }
                    }
                } else if kind == SIZE_RESTORED || kind == SIZE_MAXIMIZED {
                    update_window_region(hwnd, inner);
                    let (w, _) = client_size(hwnd);
                    let dpi = window_dpi(hwnd);
                    if w > 0 {
                        let mut v = inner.view.borrow_mut();
                        let sl = layout::strip_layout(w, v.titles.len(), dpi, v.scroll_x);
                        v.scroll_x = sl.scroll_x;
                        if let Some(active_idx) = v.active {
                            v.scroll_x = layout::ensure_tab_visible(
                                w,
                                v.titles.len(),
                                dpi,
                                v.scroll_x,
                                active_idx,
                            );
                        }
                    }
                    let suppressed = inner.view.borrow().suppress_doc_sync;
                    if !suppressed {
                        let doc_to_restore = {
                            let mut v = inner.view.borrow_mut();
                            if v.was_minimized {
                                v.was_minimized = false;
                                v.last_doc_rect = None;
                                v.active_doc
                            } else {
                                None
                            }
                        };
                        if let Some(doc) = doc_to_restore {
                            if unsafe { IsWindow(Some(doc)).as_bool() } {
                                if unsafe { IsIconic(doc).as_bool() } {
                                    let _ = unsafe { ShowWindow(doc, SW_RESTORE) };
                                }
                                if let Some(frame_rect) =
                                    client_rect_screen(hwnd).filter(|&r| is_valid_frame_rect(r))
                                {
                                    let dpi = window_dpi(hwnd);
                                    let border = frame_border_px(hwnd, inner.hollow_body, dpi);
                                    let dr =
                                        layout::document_rect_with_border(frame_rect, dpi, border);
                                    let vis = unsafe { IsWindowVisible(doc).as_bool() };
                                    let wr = crate::win::window::doc_window_rect(doc, dr);
                                    crate::win::window::raise_and_position(doc, wr, vis, false);
                                    let _ = unsafe { SetForegroundWindow(doc) };
                                    crate::win::window::place_behind(hwnd, doc);
                                }
                            }
                        } else {
                            sync_active_doc_for(hwnd, inner, None, false);
                        }
                    }
                    invalidate_frame(hwnd, inner.hollow_body);
                }
            }
            LRESULT(0)
        }

        WM_WINDOWPOSCHANGED => {
            // SAFETY: lparam points to WINDOWPOS during WM_WINDOWPOSCHANGED.
            let wp = unsafe { &*(lparam.0 as *const WINDOWPOS) };
            let moved_or_sized =
                (wp.flags & (SWP_NOMOVE | SWP_NOSIZE)) != (SWP_NOMOVE | SWP_NOSIZE);
            if moved_or_sized {
                if let Some(inner) = get_inner(hwnd) {
                    update_window_region(hwnd, inner);
                    sync_active_doc_for(hwnd, inner, None, false);
                }
            }
            unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
        }

        WM_DPICHANGED => {
            let new_dpi = (wparam.0 & 0xFFFF) as u32;
            // SAFETY: lparam points to Windows' suggested RECT for the new monitor DPI.
            let suggested = unsafe { *(lparam.0 as *const RECT) };
            let _ = unsafe {
                SetWindowPos(
                    hwnd,
                    None,
                    suggested.left,
                    suggested.top,
                    suggested.right - suggested.left,
                    suggested.bottom - suggested.top,
                    SWP_NOZORDER | SWP_NOACTIVATE,
                )
            };
            if let Some(inner) = get_inner(hwnd) {
                update_window_region(hwnd, inner);
                sync_active_doc_for(hwnd, inner, Some(new_dpi.max(1)), true);
                invalidate_frame(hwnd, inner.hollow_body);
            }
            LRESULT(0)
        }

        WM_DISPLAYCHANGE => {
            if !unsafe { IsIconic(hwnd).as_bool() } {
                if unsafe { IsZoomed(hwnd).as_bool() } {
                    let _ = unsafe {
                        SetWindowPos(
                            hwnd,
                            None,
                            0,
                            0,
                            0,
                            0,
                            SWP_NOMOVE
                                | SWP_NOSIZE
                                | SWP_NOZORDER
                                | SWP_NOACTIVATE
                                | SWP_FRAMECHANGED,
                        )
                    };
                    if let Some(inner) = get_inner(hwnd) {
                        update_window_region(hwnd, inner);
                        sync_active_doc_for(hwnd, inner, None, true);
                        invalidate_frame(hwnd, inner.hollow_body);
                    }
                } else {
                    let monitors = crate::win::discover::display_monitors();
                    if !monitors.is_empty() {
                        if let Some(cur) = client_rect_screen(hwnd) {
                            // Same rule as a dropped group: it may hang past a screen edge,
                            // and only comes back when its strip would be out of reach (a
                            // monitor went away, the resolution shrank).
                            let clamped =
                                layout::keep_strip_reachable(cur, &monitors, window_dpi(hwnd));
                            if clamped != cur {
                                let _ = unsafe {
                                    SetWindowPos(
                                        hwnd,
                                        None,
                                        clamped.left,
                                        clamped.top,
                                        clamped.width().max(1),
                                        clamped.height().max(1),
                                        SWP_NOZORDER | SWP_NOACTIVATE,
                                    )
                                };
                                if let Some(inner) = get_inner(hwnd) {
                                    update_window_region(hwnd, inner);
                                    sync_active_doc_for(hwnd, inner, None, true);
                                    invalidate_frame(hwnd, inner.hollow_body);
                                }
                            }
                        }
                    }
                }
            }
            unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
        }

        WM_MOUSEMOVE => {
            // A capture is only ever taken on a button-down (tab press / drag). If it is still
            // held while no button is down, its button-up was lost; drop it now so the next
            // click over another frame (all frames share this thread) is not routed here.
            const MK_ANY_BUTTON: usize = 0x0001 | 0x0002 | 0x0010; // MK_LBUTTON | MK_RBUTTON | MK_MBUTTON
            if wparam.0 & MK_ANY_BUTTON == 0 && unsafe { GetCapture() } == hwnd {
                crate::trace::log(format_args!("stale capture released on {:?}", hwnd.0));
                // SAFETY: releases a capture this thread holds; WM_CAPTURECHANGED resets state.
                let _ = unsafe { ReleaseCapture() };
            }
            let mut should_redraw = false;
            let mut need_track = false;
            let mut hollow_body = false;
            let mut arm_tooltip = false;
            let mut hide_tooltip = false;
            let mut swap_tooltip = false;
            let mut start_slide = false;
            if let Some(inner) = get_inner(hwnd) {
                hollow_body = inner.hollow_body;
                let (x, y) = lparam_xy(lparam);
                let (w, _) = client_size(hwnd);
                let dpi = window_dpi(hwnd);

                // Chrome-style tab drag: horizontal reorder inside the strip corridor,
                // vertical tear-off detach when pulled outside, and live window movement +
                // re-dock drop indicator while holding the mouse button.
                // Moving a window this thread owns (a lone tab drags its own frame) is
                // synchronous and re-enters this procedure: move only once `view` is released.
                let mut tear_off_move: Option<(HWND, i32, i32)> = None;
                // Client point the press on a lone tab began at, once it is dragged away.
                let mut move_loop_from: Option<(i32, i32)> = None;
                let drag_handled = {
                    let mut view = inner.view.borrow_mut();
                    if let Some(mut drag) = view.drag_tab {
                        if drag.tear_off.is_none()
                            && !drag.tear_off_requested
                            && lone_tab_carries_window(
                                view.titles.len(),
                                x - drag.start_x,
                                y - drag.start_y,
                                layout::scale(6, dpi),
                            )
                        {
                            move_loop_from = Some((drag.start_x, drag.start_y));
                        } else if let Some(to) = drag.tear_off {
                            let (sx, sy) = cursor_screen(hwnd, x, y);
                            if to.last == Some((sx, sy)) {
                                // Moving the window under a still cursor sends another
                                // `WM_MOUSEMOVE` at the same point: nothing to do.
                                return LRESULT(0);
                            }
                            // `drag` is written back to `view.drag_tab` below.
                            drag.tear_off = Some(TearOffDrag {
                                last: Some((sx, sy)),
                                ..to
                            });
                            tear_off_move = Some((to.hwnd, sx - to.grab_x, sy - to.grab_y));
                            // One pending notification is enough: App reads the latest point.
                            let mut queue = inner.queue.borrow_mut();
                            if matches!(queue.back(), Some(FrameMsg::TearOffMoved { .. })) {
                                queue.pop_back();
                            }
                            queue.push_back(FrameMsg::TearOffMoved {
                                screen_x: sx,
                                screen_y: sy,
                            });
                        } else if !drag.tear_off_requested {
                            if layout::is_tear_off_y(y, dpi) {
                                drag.tear_off_requested = true;
                                drag.active = true;
                                hide_tooltip = true;
                                view.slide.set(drag.index, 0.0);
                                view.raised = None;
                                should_redraw = true;
                                let screen = cursor_screen(hwnd, x, y);
                                inner.queue.borrow_mut().push_back(FrameMsg::BeginTearOff {
                                    index: drag.index,
                                    screen_x: screen.0,
                                    screen_y: screen.1,
                                });
                            } else {
                                let threshold = layout::scale(6, dpi);
                                if !drag.active && (x - drag.start_x).abs() >= threshold {
                                    drag.active = true;
                                    hide_tooltip = true;
                                    // Like Chrome: no hover highlight while a tab is dragged
                                    // (it would stay on a slot other tabs slide through).
                                    view.hover = Hit::Nothing;
                                    should_redraw = true;
                                }
                                if drag.active && w > 0 {
                                    let sl = layout::strip_layout(
                                        w,
                                        view.titles.len(),
                                        dpi,
                                        view.scroll_x,
                                    );
                                    let attached_count = view.titles.len();
                                    if attached_count >= 2 {
                                        // Like Chrome: the tab follows the cursor and swaps
                                        // with a neighbour once its centre crosses into it.
                                        let tw = sl.tab_w.max(1);
                                        let last = attached_count.min(view.titles.len()).max(1) - 1;
                                        let slot_x0 =
                                            |i: usize| sl.tabs_left + i as i32 * tw - sl.scroll_x;
                                        let tab_x0 =
                                            (x - drag.grab_dx).clamp(slot_x0(0), slot_x0(last));
                                        let centre = tab_x0 + tw / 2 - sl.tabs_left + sl.scroll_x;
                                        let target =
                                            (centre.max(0) / tw).clamp(0, last as i32) as usize;
                                        if target != drag.index {
                                            inner.queue.borrow_mut().push_back(
                                                FrameMsg::ReorderTab {
                                                    from: drag.index,
                                                    to: target,
                                                },
                                            );
                                            // Show the new order now; App confirms it shortly.
                                            reorder_view(&mut view, drag.index, target);
                                            view.slide.on_reorder(drag.index, target, tw);
                                            drag.index = target;
                                        }
                                        view.slide
                                            .set(drag.index, (tab_x0 - slot_x0(drag.index)) as f32);
                                        view.raised = Some(drag.index);
                                        start_slide = true;
                                        should_redraw = true;
                                    }
                                }
                            }
                        }
                        view.drag_tab = move_loop_from.is_none().then_some(drag);
                        true
                    } else {
                        false
                    }
                };
                if let Some((cx, cy)) = move_loop_from {
                    hand_to_move_loop(hwnd, cx, cy);
                    return LRESULT(0);
                }
                if let Some((to, left, top)) = tear_off_move {
                    crate::win::window::move_async(to, left, top);
                }
                if drag_handled {
                    if hide_tooltip {
                        cancel_tooltip(hwnd, inner);
                    }
                    if start_slide {
                        start_slide_timer(hwnd, inner);
                    }
                    if should_redraw {
                        invalidate_strip(hwnd, hollow_body);
                    }
                    return LRESULT(0);
                }

                let mut view = inner.view.borrow_mut();
                let hit = layout::hit_test_scrolled(w, view.titles.len(), dpi, view.scroll_x, x, y);
                if view.hover != hit {
                    view.hover = hit;
                    should_redraw = true;
                }
                match hit {
                    Hit::Tab(i) | Hit::TabClose(i) => {
                        if view.tooltip_tab != Some(i) {
                            view.tooltip_tab = Some(i);
                            // Like Chrome: once a card is up, moving to the next tab swaps
                            // it at once instead of hiding and waiting again.
                            if inner.tooltip.borrow().is_visible() {
                                swap_tooltip = true;
                            } else {
                                hide_tooltip = true;
                                arm_tooltip = true;
                            }
                        }
                    }
                    _ => {
                        if view.tooltip_tab.is_some() {
                            view.tooltip_tab = None;
                            hide_tooltip = true;
                        }
                    }
                }
                if !view.tracking_leave {
                    view.tracking_leave = true;
                    need_track = true;
                }
            }
            if hide_tooltip {
                if let Some(inner) = get_inner(hwnd) {
                    let _ = unsafe { KillTimer(Some(hwnd), TIMER_TOOLTIP) };
                    inner.tooltip.borrow_mut().hide();
                }
            }
            if arm_tooltip || swap_tooltip {
                let delay = if swap_tooltip {
                    TOOLTIP_SWAP_DELAY_MS
                } else {
                    TOOLTIP_DELAY_MS
                };
                // SAFETY: one-shot hover card delay on this live frame handle.
                let _ = unsafe { SetTimer(Some(hwnd), TIMER_TOOLTIP, delay, None) };
            }
            if need_track {
                let mut tme = TRACKMOUSEEVENT {
                    cbSize: std::mem::size_of::<TRACKMOUSEEVENT>() as u32,
                    dwFlags: TME_LEAVE,
                    hwndTrack: hwnd,
                    dwHoverTime: 0,
                };
                // SAFETY: valid TRACKMOUSEEVENT struct for this live hwnd.
                let _ = unsafe { TrackMouseEvent(&mut tme) };
            }
            if should_redraw {
                invalidate_strip(hwnd, hollow_body);
            }
            LRESULT(0)
        }

        WM_TIMER => {
            if wparam.0 == TIMER_SLIDE {
                if let Some(inner) = get_inner(hwnd) {
                    let moving = {
                        let mut v = inner.view.borrow_mut();
                        let now = Instant::now();
                        let dt = v.slide_tick.map_or(SLIDE_FRAME_MS as f32, |t| {
                            now.duration_since(t).as_secs_f32() * 1000.0
                        });
                        v.slide_tick = Some(now);
                        let pinned = v
                            .drag_tab
                            .filter(|d| d.active && d.tear_off.is_none() && !d.tear_off_requested)
                            .map(|d| d.index);
                        let moving = v.slide.step(dt, pinned);
                        if !moving {
                            v.slide_tick = None;
                            if pinned.is_none() {
                                v.raised = None;
                            }
                        }
                        moving
                    };
                    if !moving {
                        // SAFETY: stops this frame's own animation timer.
                        let _ = unsafe { KillTimer(Some(hwnd), TIMER_SLIDE) };
                    }
                    invalidate_strip(hwnd, inner.hollow_body);
                }
                return LRESULT(0);
            }
            if wparam.0 == TIMER_TOOLTIP {
                let _ = unsafe { KillTimer(Some(hwnd), TIMER_TOOLTIP) };
                if let Some(inner) = get_inner(hwnd) {
                    let payload = {
                        let v = inner.view.borrow();
                        if v.drag_tab.is_some() {
                            None
                        } else {
                            v.tooltip_tab.and_then(|idx| {
                                let preview = v.previews.get(idx)?.clone();
                                if preview.title.trim().is_empty() {
                                    return None;
                                }
                                Some((idx, preview, v.titles.len(), v.scroll_x))
                            })
                        }
                    };
                    if let Some((idx, preview, tab_count, scroll_x)) = payload {
                        if let Some(frame_rect) = client_rect_screen(hwnd) {
                            let dpi = window_dpi(hwnd);
                            let sl =
                                layout::strip_layout(frame_rect.width(), tab_count, dpi, scroll_x);
                            let tab_x0 =
                                sl.tabs_left + (idx as i32).saturating_mul(sl.tab_w) - sl.scroll_x;
                            // Card's left edge lines up with the tab, as in Chrome.
                            let anchor_x = frame_rect.left + tab_x0.max(sl.tabs_left);
                            let anchor_y = frame_rect.top
                                + layout::scale(layout::STRIP_HEIGHT_DIP, dpi)
                                + layout::scale(4, dpi);
                            let theme = inner
                                .renderer
                                .borrow()
                                .as_ref()
                                .map(TabStripRenderer::theme)
                                .unwrap_or(ThemeMode::DarkGray);
                            inner
                                .tooltip
                                .borrow_mut()
                                .show(&preview, anchor_x, anchor_y, dpi, theme);
                        }
                    }
                }
                return LRESULT(0);
            }
            unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
        }

        WM_MOUSELEAVE => {
            let mut should_redraw = false;
            let mut hollow_body = false;
            if let Some(inner) = get_inner(hwnd) {
                cancel_tooltip(hwnd, inner);
                hollow_body = inner.hollow_body;
                let mut view = inner.view.borrow_mut();
                view.tracking_leave = false;
                if view.hover != Hit::Nothing {
                    view.hover = Hit::Nothing;
                    should_redraw = true;
                }
            }
            if should_redraw {
                invalidate_strip(hwnd, hollow_body);
            }
            LRESULT(0)
        }

        WM_MOUSEWHEEL => {
            let mut should_redraw = false;
            let mut hollow_body = false;
            if let Some(inner) = get_inner(hwnd) {
                cancel_tooltip(hwnd, inner);
                hollow_body = inner.hollow_body;
                let (sx, sy) = lparam_xy(lparam);
                let mut pt = POINT { x: sx, y: sy };
                if unsafe { ScreenToClient(hwnd, &mut pt).as_bool() } {
                    let (w, _) = client_size(hwnd);
                    let dpi = window_dpi(hwnd);
                    let strip_h = layout::scale(layout::STRIP_HEIGHT_DIP, dpi);
                    if pt.y >= 0 && pt.y < strip_h && w > 0 {
                        let delta = ((wparam.0 >> 16) as i16) as i32;
                        let mut view = inner.view.borrow_mut();
                        let sl = layout::strip_layout(w, view.titles.len(), dpi, view.scroll_x);
                        if sl.overflowing && delta != 0 {
                            let notches = (delta.abs() / 120).max(1);
                            let step = sl.tab_w.saturating_mul(notches);
                            let next = if delta > 0 {
                                sl.scroll_x.saturating_sub(step)
                            } else {
                                sl.scroll_x.saturating_add(step)
                            }
                            .clamp(0, sl.max_scroll);
                            if next != view.scroll_x {
                                view.scroll_x = next;
                                view.hover = layout::hit_test_scrolled(
                                    w,
                                    view.titles.len(),
                                    dpi,
                                    view.scroll_x,
                                    pt.x,
                                    pt.y,
                                );
                                should_redraw = true;
                            }
                        }
                    }
                }
            }
            if should_redraw {
                invalidate_strip(hwnd, hollow_body);
            }
            LRESULT(0)
        }

        WM_MOUSEACTIVATE => {
            // A strip is never activated by a click (see WS_EX_NOACTIVATE at creation): all
            // strips share this thread, and activating one raises it above the strip the user
            // actually clicked. The Office document keeps the keyboard; every strip action that
            // needs a document in front activates that document itself. Tab drags still get
            // their mouse capture while the button is held.
            crate::trace::log(format_args!(
                "MOUSEACTIVATE frame={:?} fg={:?} -> NOACTIVATE",
                hwnd.0,
                click_foreground().0
            ));
            LRESULT(MA_NOACTIVATE as isize)
        }

        WM_LBUTTONDOWN => {
            if reroute_stray_click(hwnd, msg, wparam) {
                return LRESULT(0);
            }
            let mut should_redraw = false;
            let mut hollow_body = false;
            if let Some(inner) = get_inner(hwnd) {
                cancel_tooltip(hwnd, inner);
                hollow_body = inner.hollow_body;
                let (x, y) = lparam_xy(lparam);
                let (w, _) = client_size(hwnd);
                let dpi = window_dpi(hwnd);
                let (tab_count, scroll_x) = {
                    let v = inner.view.borrow();
                    (v.titles.len(), v.scroll_x)
                };
                let hit = layout::hit_test_scrolled(w, tab_count, dpi, scroll_x, x, y);
                {
                    // Strip buttons ("+", "×", scroll arrows) must not leave the keyboard on the
                    // strip: on button-up, hand the foreground to the Office window of this
                    // group the user was in (its dialog or document), or to the active document
                    // when the click came from another app.
                    let mut v = inner.view.borrow_mut();
                    let fg = click_foreground();
                    v.refocus_on_up = if needs_refocus_after_click(hit) {
                        match v.active_doc {
                            Some(doc) if same_process(fg, doc) => Some(fg),
                            other => other,
                        }
                    } else {
                        None
                    };
                }
                match hit {
                    Hit::Tab(i) => {
                        inner.queue.borrow_mut().push_back(FrameMsg::SelectTab(i));
                        let can_drag = {
                            let mut v = inner.view.borrow_mut();
                            // Even a lone tab drags: pulled off the strip, it moves its window.
                            if tab_count >= 1 {
                                let sl = layout::strip_layout(w, tab_count, dpi, scroll_x);
                                let tab_x0 = sl.tabs_left + i as i32 * sl.tab_w - sl.scroll_x
                                    + v.slide.offset_px(i);
                                v.drag_tab = Some(TabDrag {
                                    index: i,
                                    start_x: x,
                                    start_y: y,
                                    grab_dx: x - tab_x0,
                                    active: false,
                                    tear_off: None,
                                    tear_off_requested: false,
                                });
                                true
                            } else {
                                false
                            }
                        };
                        if can_drag {
                            // SAFETY: captures mouse until WM_LBUTTONUP / WM_CAPTURECHANGED.
                            unsafe {
                                SetCapture(hwnd);
                            }
                        }
                    }
                    Hit::ScrollLeft | Hit::ScrollRight => {
                        let mut view = inner.view.borrow_mut();
                        let sl = layout::strip_layout(w, view.titles.len(), dpi, view.scroll_x);
                        let step = sl.tab_w.max(1);
                        let next = if hit == Hit::ScrollLeft {
                            sl.scroll_x.saturating_sub(step)
                        } else {
                            sl.scroll_x.saturating_add(step)
                        }
                        .clamp(0, sl.max_scroll);
                        if next != view.scroll_x {
                            view.scroll_x = next;
                            view.hover = layout::hit_test_scrolled(
                                w,
                                view.titles.len(),
                                dpi,
                                view.scroll_x,
                                x,
                                y,
                            );
                            should_redraw = true;
                        }
                    }
                    Hit::TabClose(_) | Hit::NewTab => {
                        // Fire CloseTab / NewTab on mouse-up so releasing the mouse button
                        // cannot steal focus from Word's "Save your changes?" modal dialog.
                        inner.view.borrow_mut().pressed_hit = Some(hit);
                        // SAFETY: capturing mouse on this live window until WM_LBUTTONUP.
                        unsafe {
                            SetCapture(hwnd);
                        }
                    }
                    _ => {
                        if let Some(fmsg) = hit_to_msg(hit, false) {
                            inner.queue.borrow_mut().push_back(fmsg);
                        }
                    }
                }
            }
            if should_redraw {
                invalidate_strip(hwnd, hollow_body);
            }
            LRESULT(0)
        }

        WM_LBUTTONUP => {
            if let Some(inner) = get_inner(hwnd) {
                let refocus = inner.view.borrow_mut().refocus_on_up.take();
                if let Some(doc) = refocus {
                    // SAFETY: read-only queries, then a foreground switch this thread is
                    // entitled to (it received the click). Skipped when this Office app already
                    // owns the foreground (its own dialog or new document wins).
                    unsafe {
                        let fg = GetForegroundWindow();
                        if IsWindow(Some(doc)).as_bool() && !same_process(fg, doc) {
                            let ok = SetForegroundWindow(doc).as_bool();
                            crate::trace::log(format_args!(
                                "refocus after strip click {:?} ok={ok}",
                                doc.0
                            ));
                        }
                    }
                }
                let (pressed, drag, had_drop_ind) = {
                    let mut v = inner.view.borrow_mut();
                    (
                        v.pressed_hit.take(),
                        v.drag_tab.take(),
                        v.drop_indicator.take().is_some(),
                    )
                };
                if drag.is_some() || pressed.is_some() {
                    // SAFETY: balanced ReleaseCapture after SetCapture in WM_LBUTTONDOWN.
                    let _ = unsafe { ReleaseCapture() };
                }
                if let Some(drag) = drag {
                    if drag.tear_off.is_some() {
                        let (x, y) = lparam_xy(lparam);
                        let (sx, sy) = cursor_screen(hwnd, x, y);
                        inner.queue.borrow_mut().push_back(FrameMsg::EndTearOff {
                            screen_x: sx,
                            screen_y: sy,
                            drop: true,
                        });
                    } else if !drag.tear_off_requested {
                        inner.queue.borrow_mut().push_back(FrameMsg::FinishTabDrag);
                        if drag.active {
                            start_slide_timer(hwnd, inner);
                        }
                    }
                    if had_drop_ind {
                        invalidate_strip(hwnd, inner.hollow_body);
                    }
                }
                if let Some(pressed_hit) = pressed {
                    let (x, y) = lparam_xy(lparam);
                    let (w, _) = client_size(hwnd);
                    let dpi = window_dpi(hwnd);
                    let (tab_count, scroll_x) = {
                        let v = inner.view.borrow();
                        (v.titles.len(), v.scroll_x)
                    };
                    let hit = layout::hit_test_scrolled(w, tab_count, dpi, scroll_x, x, y);
                    if hit == pressed_hit {
                        if let Some(fmsg) = hit_to_msg(hit, false) {
                            inner.queue.borrow_mut().push_back(fmsg);
                        }
                        inner.view.borrow_mut().hover = Hit::Nothing;
                        invalidate_strip(hwnd, inner.hollow_body);
                    }
                }
            }
            LRESULT(0)
        }

        WM_CAPTURECHANGED => {
            if let Some(inner) = get_inner(hwnd) {
                let (aborted_tear_off, need_redraw) = {
                    let mut v = inner.view.borrow_mut();
                    v.pressed_hit = None;
                    let drag = v.drag_tab.take();
                    let tear_off = drag.and_then(|d| d.tear_off);
                    if drag.is_some() && !v.slide.is_settled(None) {
                        // Capture lost mid-drag: let the tabs settle instead of freezing.
                        v.slide_tick = None;
                        let _ = unsafe { SetTimer(Some(hwnd), TIMER_SLIDE, SLIDE_FRAME_MS, None) };
                    }
                    let had_drop = v.drop_indicator.take().is_some();
                    let had_hover = v.hover != Hit::Nothing;
                    if had_hover {
                        v.hover = Hit::Nothing;
                    }
                    (tear_off, had_drop || had_hover)
                };
                if aborted_tear_off.is_some() {
                    // Capture lost mid-drag (a dialog, Alt+Tab): the group stays where it is and
                    // is not dropped on a strip that happens to be under the cursor.
                    let (sx, sy) = cursor_screen(hwnd, 0, 0);
                    inner.queue.borrow_mut().push_back(FrameMsg::EndTearOff {
                        screen_x: sx,
                        screen_y: sy,
                        drop: false,
                    });
                }
                if need_redraw {
                    invalidate_strip(hwnd, inner.hollow_body);
                }
            }
            LRESULT(0)
        }

        WM_MBUTTONDOWN => {
            if reroute_stray_click(hwnd, msg, wparam) {
                return LRESULT(0);
            }
            if let Some(inner) = get_inner(hwnd) {
                cancel_tooltip(hwnd, inner);
                let (x, y) = lparam_xy(lparam);
                let (w, _) = client_size(hwnd);
                let dpi = window_dpi(hwnd);
                let (tab_count, scroll_x) = {
                    let v = inner.view.borrow();
                    (v.titles.len(), v.scroll_x)
                };
                let hit = layout::hit_test_scrolled(w, tab_count, dpi, scroll_x, x, y);
                if let Some(fmsg) = hit_to_msg(hit, true) {
                    inner.queue.borrow_mut().push_back(fmsg);
                }
            }
            LRESULT(0)
        }

        WM_RBUTTONUP => {
            if let Some(inner) = get_inner(hwnd) {
                cancel_tooltip(hwnd, inner);
            }
            let (x, y) = lparam_xy(lparam);
            // Read tab hit and drop the RefCell borrow BEFORE TrackPopupMenu, which runs a
            // nested modal message loop that synchronously re-enters wndproc.
            let target = get_inner(hwnd).and_then(|inner| {
                let (w, _) = client_size(hwnd);
                let dpi = window_dpi(hwnd);
                let view = inner.view.borrow();
                let hit = layout::hit_test_scrolled(w, view.titles.len(), dpi, view.scroll_x, x, y);
                match hit {
                    Hit::Tab(i) | Hit::TabClose(i) if i < view.titles.len() => Some(Some(i)),
                    // Empty strip space: only the group-wide entry.
                    Hit::Nothing | Hit::Caption => Some(None),
                    _ => None,
                }
            });
            if let Some(tab) = target {
                let mut pt = POINT { x, y };
                // SAFETY: converts client point to screen coordinates for TrackPopupMenu.
                if unsafe { ClientToScreen(hwnd, &mut pt).as_bool() } {
                    show_strip_menu(hwnd, tab, pt);
                }
            }
            LRESULT(0)
        }

        // Empty strip space is reported as the caption (so it drags the group), which makes a
        // right-click there non-client: offer the group menu instead of the system menu.
        WM_NCRBUTTONUP if wparam.0 as u32 == HTCAPTION => {
            if let Some(inner) = get_inner(hwnd) {
                cancel_tooltip(hwnd, inner);
            }
            let (x, y) = lparam_xy(lparam);
            show_strip_menu(hwnd, None, POINT { x, y });
            LRESULT(0)
        }

        WM_CLOSE => {
            if let Some(inner) = get_inner(hwnd) {
                inner.queue.borrow_mut().push_back(FrameMsg::CloseGroup);
            }
            LRESULT(0)
        }

        WM_NCDESTROY => {
            let _ = unsafe { KillTimer(Some(hwnd), TIMER_TOOLTIP) };
            // SAFETY: reclaim the raw Rc stored during WM_NCCREATE and clear GWLP_USERDATA.
            let ptr =
                unsafe { GetWindowLongPtrW(hwnd, GWLP_USERDATA) } as usize as *const FrameInner;
            unsafe { SetWindowLongPtrW(hwnd, GWLP_USERDATA, 0) };
            if !ptr.is_null() {
                unsafe {
                    let inner = Rc::from_raw(ptr);
                    inner.tooltip.borrow_mut().destroy();
                    drop(inner);
                }
            }
            unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) }
        }

        _ => unsafe { DefWindowProcW(hwnd, msg, wparam, lparam) },
    }
}

#[cfg(test)]
mod tests {
    use super::*;
    use windows::Win32::Graphics::Gdi::{GetUpdateRect, ValidateRect};

    /// A lone tab torn off its strip drags its own frame: the move runs synchronously on this
    /// thread and re-enters the window procedure (`WM_WINDOWPOSCHANGED`), which must not find
    /// the view still borrowed.
    #[test]
    fn dragging_a_lone_tab_moves_its_own_frame() {
        let frame = Frame::create(AppKind::Word).expect("frame window");
        frame.inner.view.borrow_mut().drag_tab = Some(TabDrag {
            index: 0,
            start_x: 0,
            start_y: 0,
            grab_dx: 0,
            active: true,
            tear_off: None,
            tear_off_requested: true,
        });
        assert!(frame.attach_tear_off_drag(frame.hwnd, 0, 0));
        let (x, y) = (40i32, 30i32);
        let (sx, sy) = cursor_screen(frame.hwnd, x, y);
        // SAFETY: synchronous message to a window this test thread owns.
        unsafe {
            SendMessageW(
                frame.hwnd,
                WM_MOUSEMOVE,
                Some(WPARAM(0x0001)),
                Some(LPARAM(((y << 16) | (x & 0xFFFF)) as isize)),
            );
        }
        let r = crate::win::window::get_rect(frame.hwnd).expect("frame rect");
        assert_eq!((r.left, r.top), (sx, sy));
        assert!(matches!(
            frame.inner.queue.borrow().back(),
            Some(FrameMsg::TearOffMoved { .. })
        ));
    }

    #[test]
    fn only_a_lone_tab_carries_its_window_and_only_past_the_threshold() {
        assert!(!lone_tab_carries_window(1, 5, -5, 6));
        assert!(lone_tab_carries_window(1, 6, 0, 6));
        assert!(lone_tab_carries_window(1, 0, -6, 6));
        assert!(
            !lone_tab_carries_window(2, 40, 40, 6),
            "several tabs reorder / tear off"
        );
    }

    /// Like Chrome: dragging the only tab, even within the strip, hands the move to Windows'
    /// move loop (as a drag by the empty area does) instead of waiting for a tear-off.
    #[test]
    fn dragging_the_only_tab_within_the_strip_moves_the_window() {
        let frame = shown_frame(AppKind::Word, -37_000, -37_000);
        frame.set_tabs(vec!["A".into()], Some(0));
        frame.inner.view.borrow_mut().drag_tab = Some(TabDrag {
            index: 0,
            start_x: 20,
            start_y: 4,
            grab_dx: 0,
            active: false,
            tear_off: None,
            tear_off_requested: false,
        });
        let (x, y) = (20i32, 4 + layout::scale(6, frame.dpi()));
        // SAFETY: synchronous message to a window this test thread owns.
        unsafe {
            SendMessageW(
                frame.hwnd,
                WM_MOUSEMOVE,
                Some(WPARAM(0x0001)),
                Some(LPARAM(((y << 16) | (x & 0xFFFF)) as isize)),
            );
        }
        assert!(frame.inner.view.borrow().drag_tab.is_none());
        assert!(!frame
            .drain_msgs()
            .iter()
            .any(|m| matches!(m, FrameMsg::BeginTearOff { .. })));
    }

    /// A shown frame of `app` with two tabs, off every monitor at `(left, top)` so the test
    /// flashes nothing on screen. Frames created later sit above it in z-order.
    fn shown_frame(app: AppKind, left: i32, top: i32) -> Frame {
        let frame = Frame::create(app).expect("frame window");
        frame.set_geometry(Rect {
            left,
            top,
            right: left + 800,
            bottom: top + 600,
        });
        frame.set_tabs(vec!["A".into(), "B".into()], Some(0));
        frame.show();
        frame
    }

    fn on_strip(frame: &Frame) -> (i32, i32) {
        let r = frame.rect().unwrap();
        (
            r.left + 20,
            r.top + layout::scale(layout::STRIP_HEIGHT_DIP, frame.dpi()) / 2,
        )
    }

    /// Moving a strip by its empty area over another strip of the app shows the drop slot
    /// there; letting go asks the host to fold the whole group into that strip's group.
    #[test]
    fn moving_a_strip_over_another_strip_of_the_app_drops_the_group_there() {
        let target = shown_frame(AppKind::Word, -25_000, -25_000);
        let mover = shown_frame(AppKind::Word, -24_000, -24_000);
        let (x, y) = on_strip(&target);

        group_move_step(mover.hwnd, &mover.inner, x, y);
        assert_eq!(target.inner.view.borrow().drop_indicator, Some(0));

        group_move_end(mover.hwnd, &mover.inner, false);
        assert_eq!(target.inner.view.borrow().drop_indicator, None);
        assert_eq!(
            mover.drain_msgs(),
            vec![FrameMsg::DropGroupOn {
                target: target.hwnd,
                slot: 0
            }]
        );
    }

    #[test]
    fn moving_a_strip_on_past_another_strip_takes_the_drop_slot_away() {
        let target = shown_frame(AppKind::Word, -27_000, -27_000);
        let mover = shown_frame(AppKind::Word, -26_000, -26_000);
        let (x, y) = on_strip(&target);

        group_move_step(mover.hwnd, &mover.inner, x, y);
        group_move_step(mover.hwnd, &mover.inner, x, y + 400);
        assert_eq!(target.inner.view.borrow().drop_indicator, None);

        group_move_end(mover.hwnd, &mover.inner, false);
        assert_eq!(mover.drain_msgs(), vec![FrameMsg::SelectTab(0)]);
    }

    /// Esc puts the strip back where the move started: nothing is merged.
    #[test]
    fn a_cancelled_strip_move_drops_nothing() {
        let target = shown_frame(AppKind::Word, -29_000, -29_000);
        let mover = shown_frame(AppKind::Word, -28_000, -28_000);
        let (x, y) = on_strip(&target);

        group_move_step(mover.hwnd, &mover.inner, x, y);
        group_move_end(mover.hwnd, &mover.inner, true);

        assert_eq!(target.inner.view.borrow().drop_indicator, None);
        assert!(mover.drain_msgs().is_empty());
    }

    /// Like Chrome: a group moved by its strip comes to the front for the move, document too.
    #[test]
    fn moving_a_strip_brings_its_group_to_the_front() {
        let other = shown_frame(AppKind::Word, -35_000, -35_000);
        let doc = shown_frame(AppKind::Word, -34_000, -34_000);
        let mover = shown_frame(AppKind::Word, -34_500, -34_500);
        mover.inner.view.borrow_mut().active_doc = Some(doc.hwnd);
        crate::win::window::place_above(other.hwnd, mover.hwnd);

        raise_group_for_move(mover.hwnd, &mover.inner);

        use crate::win::window::higher_in_zorder;
        assert_eq!(higher_in_zorder(doc.hwnd, other.hwnd), doc.hwnd);
        assert_eq!(higher_in_zorder(mover.hwnd, other.hwnd), mover.hwnd);
    }

    /// Let go anywhere but on another strip, the moved group's document takes the focus.
    #[test]
    fn a_strip_move_ending_off_any_strip_focuses_its_document() {
        let mover = shown_frame(AppKind::Word, -36_000, -36_000);

        group_move_end(mover.hwnd, &mover.inner, false);

        assert_eq!(mover.drain_msgs(), vec![FrameMsg::SelectTab(0)]);
    }

    /// A display change leaves a group hanging past a screen edge where the user put it (its
    /// strip still in reach), like a dropped one.
    #[test]
    fn a_display_change_leaves_a_group_hanging_past_the_edge_where_it_is() {
        let monitors = crate::win::discover::display_monitors();
        let Some(&m) = monitors.first() else {
            return;
        };
        let frame = Frame::create(AppKind::Word).expect("frame window");
        // Never shown, so nothing flashes on screen; half of it past the monitor's right edge.
        let hanging = Rect {
            left: m.right - 400,
            top: m.top + 100,
            right: m.right + 400,
            bottom: m.top + 700,
        };
        frame.set_geometry(hanging);
        // SAFETY: synchronous message to a window this test thread owns.
        unsafe { SendMessageW(frame.hwnd, WM_DISPLAYCHANGE, None, None) };
        assert_eq!(frame.rect(), Some(hanging));
    }

    /// Activating or deactivating the strip (a click on it, its move/size loop) still goes
    /// through, without Windows repainting a classic resize frame over the strip's edges (it
    /// showed as a 13 px white ring around the strip on a 125% monitor; checked on screen).
    #[test]
    fn activation_changes_go_through_without_a_frame_repaint() {
        let frame = shown_frame(AppKind::Word, -39_000, -39_000);
        assert_eq!(nc_activate_lparam(), LPARAM(-1));
        for active in [1usize, 0] {
            // SAFETY: synchronous message to a window this test thread owns.
            let r = unsafe {
                SendMessageW(
                    frame.hwnd,
                    WM_NCACTIVATE,
                    Some(WPARAM(active)),
                    Some(LPARAM(0)),
                )
            };
            assert_ne!(
                r.0, 0,
                "WM_NCACTIVATE({active}) must let the change proceed"
            );
        }
    }

    /// A press on the empty strip of a group behind another brings it to the front at once,
    /// and a click (no move) then hands the focus to its document.
    #[test]
    fn clicking_the_empty_strip_brings_the_group_forward_and_focuses_its_document() {
        let other = shown_frame(AppKind::Word, -37_000, -37_000);
        let doc = shown_frame(AppKind::Word, -36_500, -36_500);
        let clicked = shown_frame(AppKind::Word, -36_800, -36_800);
        clicked.inner.view.borrow_mut().active_doc = Some(doc.hwnd);
        crate::win::window::place_above(other.hwnd, clicked.hwnd);

        caption_pressed(clicked.hwnd, &clicked.inner);
        use crate::win::window::higher_in_zorder;
        assert_eq!(higher_in_zorder(clicked.hwnd, other.hwnd), clicked.hwnd);
        assert_eq!(higher_in_zorder(doc.hwnd, other.hwnd), doc.hwnd);

        caption_released(&clicked.inner);
        assert_eq!(clicked.drain_msgs(), vec![FrameMsg::SelectTab(0)]);
    }

    /// After a real move the move loop's own end already decided (focus or drop): the release
    /// adds nothing.
    #[test]
    fn releasing_after_a_strip_move_adds_no_second_action() {
        let mover = shown_frame(AppKind::Word, -38_000, -38_000);
        caption_pressed(mover.hwnd, &mover.inner);
        group_move_end(mover.hwnd, &mover.inner, false);
        caption_released(&mover.inner);
        assert_eq!(mover.drain_msgs(), vec![FrameMsg::SelectTab(0)]);
    }

    #[test]
    fn a_strip_of_another_app_takes_no_group_drop() {
        let target = shown_frame(AppKind::Excel, -31_000, -31_000);
        let mover = shown_frame(AppKind::Word, -30_000, -30_000);
        let (x, y) = on_strip(&target);

        group_move_step(mover.hwnd, &mover.inner, x, y);

        assert_eq!(target.inner.view.borrow().drop_indicator, None);
    }

    fn is_invalid(frame: &Frame) -> bool {
        // SAFETY: read-only paint-state query on a window this test thread owns.
        unsafe { GetUpdateRect(frame.hwnd, None, false) }.as_bool()
    }

    /// The document is dragged by its title bar and the strip rides along on every mouse
    /// move: a move alone keeps what is drawn (DWM moves the pixels), only a new size repaints.
    #[test]
    fn moving_the_group_without_resizing_repaints_nothing() {
        let frame = shown_frame(AppKind::Word, -37_000, -37_000);
        // SAFETY: plain paint-state call on a window this test thread owns.
        let _ = unsafe { ValidateRect(Some(frame.hwnd), None) };

        frame.move_group_to(
            Rect {
                left: -36_900,
                top: -36_950,
                right: -36_100,
                bottom: -36_350,
            },
            true,
        );
        assert!(!is_invalid(&frame));

        frame.move_group_to(
            Rect {
                left: -36_900,
                top: -36_950,
                right: -36_000,
                bottom: -36_350,
            },
            true,
        );
        assert!(is_invalid(&frame));
    }

    fn tearing_off_frame() -> Frame {
        let frame = Frame::create(AppKind::Word).expect("frame window");
        frame.inner.view.borrow_mut().drag_tab = Some(TabDrag {
            index: 0,
            start_x: 0,
            start_y: 0,
            grab_dx: 0,
            active: true,
            tear_off: None,
            tear_off_requested: true,
        });
        assert!(frame.attach_tear_off_drag(frame.hwnd, 0, 0));
        frame
    }

    fn send_mouse_move(frame: &Frame, x: i32, y: i32) {
        // SAFETY: synchronous message to a window this test thread owns.
        unsafe {
            SendMessageW(
                frame.hwnd,
                WM_MOUSEMOVE,
                Some(WPARAM(0x0001)),
                Some(LPARAM(((y << 16) | (x & 0xFFFF)) as isize)),
            );
        }
    }

    /// A lost capture (a dialog, Alt+Tab) ends the drag where it is, never as a drop.
    #[test]
    fn losing_the_capture_mid_tear_off_ends_the_drag_without_a_drop() {
        let frame = tearing_off_frame();
        // SAFETY: synchronous message to a window this test thread owns.
        unsafe {
            SendMessageW(frame.hwnd, WM_CAPTURECHANGED, None, None);
        }
        assert!(matches!(
            frame.inner.queue.borrow().back(),
            Some(FrameMsg::EndTearOff { drop: false, .. })
        ));
    }

    /// Moving the window under a still cursor makes Windows send another `WM_MOUSEMOVE`
    /// at the same point: that is not a drag step.
    #[test]
    fn a_still_cursor_reports_the_tear_off_position_once() {
        let frame = tearing_off_frame();
        send_mouse_move(&frame, 40, 30);
        frame.inner.queue.borrow_mut().clear();
        send_mouse_move(&frame, 40, 30);
        assert!(frame.inner.queue.borrow().is_empty());
    }

    #[test]
    fn detach_is_offered_only_when_the_group_has_another_tab() {
        let lone = strip_menu_items(Some(0), 1, false);
        assert_eq!(
            lone[0],
            (CMD_DETACH, false),
            "a lone tab already is its own group"
        );
        let two = strip_menu_items(Some(1), 2, true);
        assert_eq!(two, vec![(CMD_DETACH, true), (CMD_MERGE_ALL, true)]);
        // Right-click on the empty strip: no tab to detach.
        assert_eq!(
            strip_menu_items(None, 3, false),
            vec![(CMD_MERGE_ALL, false)]
        );
    }

    #[test]
    fn higher_in_zorder_picks_whichever_window_is_above() {
        let a = Frame::create(AppKind::Word).expect("frame window");
        let b = Frame::create(AppKind::Word).expect("frame window");
        crate::win::window::place_above(a.hwnd, b.hwnd);
        assert_eq!(crate::win::window::higher_in_zorder(a.hwnd, b.hwnd), a.hwnd);
        assert_eq!(crate::win::window::higher_in_zorder(b.hwnd, a.hwnd), a.hwnd);
        crate::win::window::place_above(b.hwnd, a.hwnd);
        assert_eq!(crate::win::window::higher_in_zorder(a.hwnd, b.hwnd), b.hwnd);
    }

    #[test]
    fn window_class_names_are_distinct_per_app() {
        assert_eq!(window_class_name(AppKind::Word), "OffTabFrameWord");
        assert_eq!(window_class_name(AppKind::Excel), "OffTabFrameExcel");
        assert_eq!(window_class_name(AppKind::PowerPoint), "OffTabFramePpt");
    }

    #[test]
    fn left_click_maps_every_control_hit_to_frame_msg() {
        assert_eq!(hit_to_msg(Hit::Tab(2), false), Some(FrameMsg::SelectTab(2)));
        assert_eq!(
            hit_to_msg(Hit::TabClose(1), false),
            Some(FrameMsg::CloseTab(1))
        );
        assert_eq!(hit_to_msg(Hit::NewTab, false), Some(FrameMsg::NewTab));
        assert_eq!(hit_to_msg(Hit::Minimize, false), Some(FrameMsg::Minimize));
        assert_eq!(
            hit_to_msg(Hit::Maximize, false),
            Some(FrameMsg::ToggleMaximize)
        );
        assert_eq!(
            hit_to_msg(Hit::CloseGroup, false),
            Some(FrameMsg::CloseGroup)
        );
        assert_eq!(hit_to_msg(Hit::Caption, false), None);
        assert_eq!(hit_to_msg(Hit::Nothing, false), None);
    }

    #[test]
    fn middle_click_closes_tab_only_on_tab_or_tab_close() {
        assert_eq!(hit_to_msg(Hit::Tab(0), true), Some(FrameMsg::CloseTab(0)));
        assert_eq!(
            hit_to_msg(Hit::TabClose(3), true),
            Some(FrameMsg::CloseTab(3))
        );
        assert_eq!(hit_to_msg(Hit::NewTab, true), None);
        assert_eq!(hit_to_msg(Hit::Minimize, true), None);
        assert_eq!(hit_to_msg(Hit::Maximize, true), None);
        assert_eq!(hit_to_msg(Hit::CloseGroup, true), None);
        assert_eq!(hit_to_msg(Hit::Caption, true), None);
        assert_eq!(hit_to_msg(Hit::Nothing, true), None);
    }

    #[test]
    fn menu_cmd_to_msg_maps_detach_merge_and_cancel() {
        assert_eq!(menu_cmd_to_msg(CMD_DETACH, 2), Some(FrameMsg::Detach(2)));
        assert_eq!(menu_cmd_to_msg(CMD_MERGE_ALL, 0), Some(FrameMsg::MergeAll));
        assert_eq!(menu_cmd_to_msg(0, 0), None);
        assert_eq!(menu_cmd_to_msg(99, 0), None);
    }

    #[test]
    fn moved_index_follows_a_drag_reorder() {
        // [A B C D], A dragged to slot 2 -> [B C A D]
        assert_eq!(
            (0..4).map(|i| moved_index(i, 0, 2)).collect::<Vec<_>>(),
            vec![2, 0, 1, 3]
        );
        // [A B C D], D dragged to slot 1 -> [A D B C]
        assert_eq!(
            (0..4).map(|i| moved_index(i, 3, 1)).collect::<Vec<_>>(),
            vec![0, 2, 3, 1]
        );
    }

    #[test]
    fn refocus_after_click_only_for_buttons_that_do_not_focus_a_document() {
        assert!(needs_refocus_after_click(Hit::NewTab));
        assert!(needs_refocus_after_click(Hit::TabClose(0)));
        assert!(needs_refocus_after_click(Hit::TabClose(3)));
        assert!(needs_refocus_after_click(Hit::ScrollLeft));
        assert!(needs_refocus_after_click(Hit::ScrollRight));
        // A tab click activates its document; `—` / `□` / `×` (group) handle focus themselves.
        assert!(!needs_refocus_after_click(Hit::Tab(0)));
        assert!(!needs_refocus_after_click(Hit::Minimize));
        assert!(!needs_refocus_after_click(Hit::Maximize));
        assert!(!needs_refocus_after_click(Hit::CloseGroup));
        assert!(!needs_refocus_after_click(Hit::Caption));
        assert!(!needs_refocus_after_click(Hit::Nothing));
    }

    #[test]
    fn valid_frame_rect_rejects_minimized_sentinel_and_accepts_left_monitor() {
        assert!(!is_valid_frame_rect(Rect {
            left: -32_000,
            top: -32_000,
            right: -32_000,
            bottom: -32_000,
        }));
        assert!(!is_valid_frame_rect(Rect {
            left: -32_000,
            top: -31_932,
            right: -32_000,
            bottom: -31_931,
        }));
        assert!(!is_valid_frame_rect(Rect {
            left: 0,
            top: 0,
            right: 100,
            bottom: 50,
        }));
        assert!(is_valid_frame_rect(Rect {
            left: 0,
            top: 0,
            right: 1920,
            bottom: 1080,
        }));
        assert!(is_valid_frame_rect(Rect {
            left: -1680,
            top: 0,
            right: 0,
            bottom: 1050,
        }));
    }
}
