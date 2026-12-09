//! Pure window-filtering logic: decides which Office top-level windows are real
//! documents eligible for tabbing (Review Focus #5) and enforces `--sandbox-only`.
//! No Win32 calls here so every rule is unit-tested.

use crate::app::AppKind;

/// Facts gathered from a top-level Office window before deciding whether to adopt it.
#[derive(Clone, PartialEq, Eq, Debug)]
pub struct WindowFacts {
    pub visible: bool,
    pub width: i32,
    pub height: i32,
    pub title: String,
    pub owner_is_null: bool,
    pub low_integrity: bool,
}

/// Returns `true` when `title` is empty or just a bare Office application name
/// (e.g. `"Word"`, `"Microsoft Word"`). Word sets this title when it closes a document
/// and recycles the `OpusApp` window into its hidden internal pool.
pub fn is_bare_app_title(title: &str) -> bool {
    let t = title.trim();
    if t.is_empty() {
        return true;
    }
    AppKind::ALL.iter().any(|app| {
        let name = app.display_name();
        t.eq_ignore_ascii_case(name) || t.eq_ignore_ascii_case(&format!("Microsoft {name}"))
    })
}

/// Returns `true` when the window looks like a real, editable Office document window
/// (not a hidden internal frame, zero-sized helper, dialog, or Protected View sandbox).
pub fn is_document_window(f: &WindowFacts) -> bool {
    if !f.visible || f.width <= 0 || f.height <= 0 || !f.owner_is_null || f.low_integrity {
        return false;
    }
    !is_bare_app_title(&f.title)
}

/// Returns `true` for a visible, unowned, medium-integrity Office window whose title is still
/// bare (e.g. PowerPoint's Start screen titled `"PowerPoint"`). Such a window may turn into a
/// document in place (`"Presentation1 - PowerPoint"`) WITHOUT raising
/// `EVENT_OBJECT_NAMECHANGE`, so the host must keep re-checking it.
pub fn is_pending_bare_window(f: &WindowFacts) -> bool {
    f.visible && f.owner_is_null && !f.low_integrity && is_bare_app_title(&f.title)
}

/// What to do with a window that was parked as "pending bare" on a periodic re-check.
#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum PendingBare {
    /// The window is gone, hidden, or already tracked: stop watching it.
    Drop,
    /// Still a bare title: keep watching.
    Keep,
    /// The title became a document title: run the normal adoption path now.
    Adopt,
}

/// Decides the next step for a parked bare-title window.
pub fn pending_bare_action(
    is_window: bool,
    visible: bool,
    tracked: bool,
    title: &str,
) -> PendingBare {
    if !is_window || !visible || tracked {
        PendingBare::Drop
    } else if is_bare_app_title(title) {
        PendingBare::Keep
    } else {
        PendingBare::Adopt
    }
}

/// Extracts the document name (filename or stem) from an Office window title, stripping
/// the trailing app name, Office status suffixes (Compatibility Mode, Read-Only, etc.),
/// and multi-window `:N` suffixes.
pub fn extract_document_name(title: &str, app: AppKind) -> Option<&str> {
    let mut s = title.trim();
    if s.is_empty() || AppKind::ALL.iter().any(|a| a.display_name() == s) {
        return None;
    }

    // Strip trailing app name (e.g. " - Word", " - Microsoft Word").
    let app_name = app.display_name();
    if let Some(rest) = strip_dash_suffix(s, app_name) {
        s = rest;
    } else {
        let ms_name = format!("Microsoft {app_name}");
        if let Some(rest) = strip_dash_suffix(s, &ms_name) {
            s = rest;
        }
    }

    // Repeatedly strip known Office status suffixes.
    const STATUS_SUFFIXES: [&str; 4] =
        ["Compatibility Mode", "Read-Only", "Saved", "Protected View"];
    loop {
        let mut stripped = false;
        for suffix in STATUS_SUFFIXES {
            if let Some(rest) = strip_dash_suffix(s, suffix) {
                s = rest;
                stripped = true;
                break;
            }
        }
        // Word's "Last saved by <author>" note after a recovered or shared document's name.
        if !stripped {
            if let Some((before, note)) = s.rsplit_once(" - ") {
                let before = before.trim_end();
                if note.trim_start().starts_with("Last saved by") && !before.is_empty() {
                    s = before;
                    stripped = true;
                }
            }
        }
        if !stripped {
            break;
        }
    }

    // Strip multi-window suffix like ":2" when Office opens a second view of one file.
    if let Some((before, after)) = s.rsplit_once(':') {
        if !after.is_empty() && after.bytes().all(|b| b.is_ascii_digit()) {
            s = before.trim_end();
        }
    }

    let s = s.trim();
    if s.is_empty() || AppKind::ALL.iter().any(|a| a.display_name() == s) {
        None
    } else {
        Some(s)
    }
}

fn strip_dash_suffix<'a>(s: &'a str, suffix: &str) -> Option<&'a str> {
    let before_suffix = s.strip_suffix(suffix)?;
    let before_spaces = before_suffix.trim_end();
    let before_dash = before_spaces.strip_suffix('-')?;
    Some(before_dash.trim_end())
}

/// Returns `true` when `path` is strictly inside `sandbox_dir` (case-insensitive on
/// Windows, enforcing a directory boundary and rejecting `..` traversal).
pub fn is_path_in_sandbox(path: &str, sandbox_dir: &str) -> bool {
    let norm_path = path.replace('/', "\\");
    let norm_dir = sandbox_dir.replace('/', "\\");
    let norm_dir = norm_dir.trim_end_matches('\\');
    if norm_path.is_empty() || norm_dir.is_empty() {
        return false;
    }
    if norm_path.split('\\').any(|seg| seg == "..") {
        return false;
    }

    let path_lc = norm_path.to_lowercase();
    let dir_lc = norm_dir.to_lowercase();
    if !path_lc.starts_with(&dir_lc) {
        return false;
    }
    let rest = &path_lc[dir_lc.len()..];
    match rest.strip_prefix('\\') {
        Some(child) => !child.trim_matches('\\').is_empty(),
        None => false,
    }
}

/// Matches a window's title against the list of regular files currently inside
/// `sandbox_dir`, returning the matched full path if found.
pub fn match_sandbox_path(
    title: &str,
    app: AppKind,
    sandbox_files: &[String],
    sandbox_dir: &str,
) -> Option<String> {
    let doc_name = extract_document_name(title, app)?;
    let doc_lc = doc_name.to_lowercase();

    for full in sandbox_files {
        if !is_path_in_sandbox(full, sandbox_dir) {
            continue;
        }
        let file_name = full.rsplit(['\\', '/']).next().unwrap_or(full.as_str());
        let file_lc = file_name.to_lowercase();
        if file_lc == doc_lc {
            return Some(full.clone());
        }
        if let Some((stem, _ext)) = file_lc.rsplit_once('.') {
            if stem == doc_lc {
                return Some(full.clone());
            }
        }
    }
    None
}

/// Whether an Excel window that just turned into the bare, empty "Excel" shell should be
/// closed: only one OffTab asked to close (its last workbook went through COM, which leaves
/// the shell behind), still on screen, with no other document open in that Excel process
/// (closing the shell quits `EXCEL.EXE`).
pub fn should_close_bare_excel_shell(
    asked_to_close: bool,
    shell_visible: bool,
    other_documents_in_process: usize,
) -> bool {
    asked_to_close && shell_visible && other_documents_in_process == 0
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn only_a_shell_left_by_an_offtab_close_with_nothing_else_open_is_closed() {
        assert!(should_close_bare_excel_shell(true, true, 0));
        // The user closed the workbook in Excel itself (File > Close): keep Excel open.
        assert!(!should_close_bare_excel_shell(false, true, 0));
        // Hidden pool window, not something on screen.
        assert!(!should_close_bare_excel_shell(true, false, 0));
        // WM_CLOSE on it would quit EXCEL.EXE with these documents.
        assert!(!should_close_bare_excel_shell(true, true, 1));
    }

    fn real_doc() -> WindowFacts {
        WindowFacts {
            visible: true,
            width: 1200,
            height: 800,
            title: "Bao cao.docx - Word".into(),
            owner_is_null: true,
            low_integrity: false,
        }
    }

    #[test]
    fn a_real_document_window_is_accepted() {
        assert!(is_document_window(&real_doc()));
    }

    #[test]
    fn powerpoint_start_screen_is_parked_as_pending_bare() {
        let start = WindowFacts {
            title: "PowerPoint".into(),
            ..real_doc()
        };
        assert!(is_pending_bare_window(&start));
        assert!(!is_document_window(&start));
        assert!(!is_pending_bare_window(&real_doc()));
        // Hidden pooled windows (Word recycles them) and owned dialogs are never parked.
        assert!(!is_pending_bare_window(&WindowFacts {
            visible: false,
            ..start.clone()
        }));
        assert!(!is_pending_bare_window(&WindowFacts {
            owner_is_null: false,
            ..start.clone()
        }));
        assert!(!is_pending_bare_window(&WindowFacts {
            low_integrity: true,
            ..start
        }));
    }

    #[test]
    fn pending_bare_adopts_once_title_becomes_a_document() {
        use PendingBare::*;
        assert_eq!(pending_bare_action(true, true, false, "PowerPoint"), Keep);
        assert_eq!(
            pending_bare_action(true, true, false, "Presentation1 - PowerPoint"),
            Adopt
        );
        assert_eq!(pending_bare_action(false, true, false, "X - Excel"), Drop);
        assert_eq!(pending_bare_action(true, false, false, "X - Excel"), Drop);
        assert_eq!(pending_bare_action(true, true, true, "X - Excel"), Drop);
    }

    #[test]
    fn words_hidden_internal_window_is_rejected() {
        let f = WindowFacts {
            visible: false,
            ..real_doc()
        };
        assert!(!is_document_window(&f));
    }

    #[test]
    fn a_zero_sized_window_is_rejected() {
        let f = WindowFacts {
            width: 0,
            height: 0,
            ..real_doc()
        };
        assert!(!is_document_window(&f));
    }

    #[test]
    fn an_untitled_window_is_rejected() {
        let f = WindowFacts {
            title: String::new(),
            ..real_doc()
        };
        assert!(!is_document_window(&f));
    }

    #[test]
    fn an_owned_window_is_rejected_because_it_is_a_dialog() {
        let f = WindowFacts {
            owner_is_null: false,
            ..real_doc()
        };
        assert!(!is_document_window(&f));
    }

    #[test]
    fn a_protected_view_window_is_rejected() {
        let f = WindowFacts {
            low_integrity: true,
            ..real_doc()
        };
        assert!(!is_document_window(&f));
    }

    #[test]
    fn bare_app_name_title_is_rejected() {
        for title in [
            "Word",
            "Microsoft Word",
            "Excel",
            "Microsoft Excel",
            "PowerPoint",
            "Microsoft PowerPoint",
            "   ",
            "",
        ] {
            assert!(is_bare_app_title(title), "{title:?} must be bare");
            let f = WindowFacts {
                title: title.into(),
                ..real_doc()
            };
            assert!(!is_document_window(&f), "title {title:?} must be rejected");
        }
        assert!(!is_bare_app_title("CV_giam_gia_Dong_Da - Word"));
    }

    #[test]
    fn extract_document_name_drops_a_last_saved_by_note() {
        assert_eq!(
            extract_document_name(
                "OFFTAB_SANDBOX_SAVEAS  -  Last saved by user - Word",
                AppKind::Word
            ),
            Some("OFFTAB_SANDBOX_SAVEAS")
        );
        assert_eq!(
            extract_document_name(
                "Bao cao  -  Last saved by Nam  -  Compatibility Mode - Word",
                AppKind::Word
            ),
            Some("Bao cao")
        );
        // A document that is itself called that keeps its name.
        assert_eq!(
            extract_document_name("Last saved by user - Word", AppKind::Word),
            Some("Last saved by user")
        );
    }

    #[test]
    fn extract_document_name_handles_office_suffixes_and_window_numbers() {
        assert_eq!(
            extract_document_name("OFFTAB_SANDBOX_1.docx - Word", AppKind::Word),
            Some("OFFTAB_SANDBOX_1.docx")
        );
        assert_eq!(
            extract_document_name(
                "OFFTAB_SANDBOX_1  -  Compatibility Mode - Word",
                AppKind::Word
            ),
            Some("OFFTAB_SANDBOX_1")
        );
        assert_eq!(
            extract_document_name("Budget.xlsx:2 - Read-Only - Excel", AppKind::Excel),
            Some("Budget.xlsx")
        );
        assert_eq!(
            extract_document_name("Deck - Saved - PowerPoint", AppKind::PowerPoint),
            Some("Deck")
        );
        assert_eq!(extract_document_name("Word", AppKind::Word), None);
        assert_eq!(extract_document_name("", AppKind::Word), None);
    }

    #[test]
    fn is_path_in_sandbox_enforces_directory_boundary_and_rejects_traversal() {
        let dir = r"C:\Users\N5\AppData\Local\OffTab\sandbox";
        assert!(is_path_in_sandbox(
            r"c:\users\n5\appdata\local\offtab\sandbox\OFFTAB_SANDBOX_1.docx",
            dir
        ));
        assert!(is_path_in_sandbox(
            "C:/Users/N5/AppData/Local/OffTab/sandbox/sub/a.docx",
            dir
        ));
        assert!(!is_path_in_sandbox(
            r"C:\Users\N5\AppData\Local\OffTab\sandbox2\a.docx",
            dir
        ));
        assert!(!is_path_in_sandbox(
            r"C:\Users\N5\AppData\Local\OffTab\sandbox\..\secret.docx",
            dir
        ));
        assert!(!is_path_in_sandbox(dir, dir));
    }

    #[test]
    fn match_sandbox_path_matches_stem_or_filename_and_ignores_real_docs() {
        let dir = r"C:\Users\N5\AppData\Local\OffTab\sandbox";
        let files = vec![
            format!(r"{dir}\OFFTAB_SANDBOX_1.docx"),
            format!(r"{dir}\OFFTAB_SANDBOX_2.docx"),
        ];
        assert_eq!(
            match_sandbox_path(
                "OFFTAB_SANDBOX_1 - Compatibility Mode - Word",
                AppKind::Word,
                &files,
                dir
            ),
            Some(format!(r"{dir}\OFFTAB_SANDBOX_1.docx"))
        );
        assert_eq!(
            match_sandbox_path("offtab_sandbox_2.docx - Word", AppKind::Word, &files, dir),
            Some(format!(r"{dir}\OFFTAB_SANDBOX_2.docx"))
        );
        assert_eq!(
            match_sandbox_path("CV_giam_gia_Dong_Da - Word", AppKind::Word, &files, dir),
            None
        );
    }
}
