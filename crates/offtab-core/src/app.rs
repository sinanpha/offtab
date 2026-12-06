/// Office application kinds that OffTab hosts in its tab strip.
#[derive(
    Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash, Debug, serde::Serialize, serde::Deserialize,
)]
pub enum AppKind {
    Word,
    Excel,
    PowerPoint,
}

impl AppKind {
    pub const ALL: [AppKind; 3] = [AppKind::Word, AppKind::Excel, AppKind::PowerPoint];

    /// Win32 window class name of the application's main frame window.
    pub fn window_class(self) -> &'static str {
        match self {
            AppKind::Word => "OpusApp",
            AppKind::Excel => "XLMAIN",
            AppKind::PowerPoint => "PPTFrameClass",
        }
    }

    /// Maps a window class name back to its application kind. Case-sensitive.
    pub fn from_window_class(class: &str) -> Option<AppKind> {
        AppKind::ALL
            .into_iter()
            .find(|app| app.window_class() == class)
    }

    pub fn display_name(self) -> &'static str {
        match self {
            AppKind::Word => "Word",
            AppKind::Excel => "Excel",
            AppKind::PowerPoint => "PowerPoint",
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn window_class_maps_both_ways() {
        for app in AppKind::ALL {
            assert_eq!(AppKind::from_window_class(app.window_class()), Some(app));
        }
        assert_eq!(AppKind::Word.window_class(), "OpusApp");
        assert_eq!(AppKind::Excel.window_class(), "XLMAIN");
        assert_eq!(AppKind::PowerPoint.window_class(), "PPTFrameClass");
    }

    #[test]
    fn unknown_class_is_none() {
        assert_eq!(AppKind::from_window_class("Notepad"), None);
        assert_eq!(AppKind::from_window_class(""), None);
        assert_eq!(AppKind::from_window_class("opusapp"), None); // phân biệt hoa thường
    }
}
