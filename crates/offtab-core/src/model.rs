//! In-memory tab model: one group per application, with the invariant that a
//! group's `active` is either `None` or points at an `Attached` tab.
//! No Win32 types: windows are identified by a plain `isize` handle value.

use crate::app::AppKind;
use crate::layout::Rect;
use crate::style::WindowStyles;

pub type Hwnd = isize;

#[derive(Clone, Copy, PartialEq, Eq, Debug)]
pub enum TabState {
    Attached,
    Detached,
}

#[derive(Clone, PartialEq, Eq, Debug)]
pub struct Tab {
    pub hwnd: Hwnd,
    pub title: String,
    pub path: Option<String>,
    pub original: WindowStyles,
    pub original_rect: Rect,
    pub state: TabState,
}

#[derive(Clone, PartialEq, Eq, Debug)]
pub struct Group {
    pub app: AppKind,
    pub tabs: Vec<Tab>,
    pub active: Option<usize>,
    pub geometry: Option<Rect>,
    pub maximized: bool,
}

#[derive(Default, Debug)]
pub struct Model {
    groups: Vec<Group>,
}

impl Model {
    pub fn new() -> Self {
        Self::default()
    }

    pub fn is_empty(&self) -> bool {
        self.groups.is_empty()
    }

    /// Adds a tab to the app's group. Does nothing if a tab with the same
    /// `hwnd` already exists in any group.
    pub fn add(&mut self, app: AppKind, tab: Tab) {
        if self.tab(tab.hwnd).is_some() {
            return;
        }
        match self.groups.iter_mut().find(|g| g.app == app) {
            Some(group) => group.tabs.push(tab),
            None => self.groups.push(Group {
                app,
                tabs: vec![tab],
                active: None,
                geometry: None,
                maximized: false,
            }),
        }
        self.fix_active(app);
    }

    /// Removes the tab. Removing a group's last tab drops the group.
    pub fn remove(&mut self, hwnd: Hwnd) -> Option<Tab> {
        let app = self.app_of(hwnd)?;
        let group = self.group_mut(app)?;
        let index = group.tabs.iter().position(|t| t.hwnd == hwnd)?;
        let tab = group.tabs.remove(index);
        if group.tabs.is_empty() {
            self.groups.retain(|g| g.app != app);
            return Some(tab);
        }
        // Keep the same tab active when a tab to its left disappears; when the
        // active tab itself disappears, `active` now names its right neighbour.
        if let Some(a) = group.active {
            if index < a {
                group.active = Some(a - 1);
            }
        }
        self.fix_active(app);
        Some(tab)
    }

    /// Makes an `Attached` tab the active one. Returns `false` (changing
    /// nothing) for an unknown or detached tab.
    pub fn activate(&mut self, hwnd: Hwnd) -> bool {
        let Some(app) = self.app_of(hwnd) else {
            return false;
        };
        let Some(group) = self.group_mut(app) else {
            return false;
        };
        match group.tabs.iter().position(|t| t.hwnd == hwnd) {
            Some(i) if group.tabs[i].state == TabState::Attached => {
                group.active = Some(i);
                true
            }
            _ => false,
        }
    }

    /// Turns an attached tab into a standalone window. The group is kept.
    pub fn detach(&mut self, hwnd: Hwnd) -> bool {
        let Some(app) = self.app_of(hwnd) else {
            return false;
        };
        let Some(tab) = self.tab_mut(hwnd) else {
            return false;
        };
        if tab.state != TabState::Attached {
            return false;
        }
        tab.state = TabState::Detached;
        self.fix_active(app);
        true
    }

    /// Puts a detached tab back into its strip and activates it.
    pub fn reattach(&mut self, hwnd: Hwnd) -> bool {
        let Some(app) = self.app_of(hwnd) else {
            return false;
        };
        let Some(group) = self.group_mut(app) else {
            return false;
        };
        let Some(i) = group.tabs.iter().position(|t| t.hwnd == hwnd) else {
            return false;
        };
        if group.tabs[i].state != TabState::Detached {
            return false;
        }
        group.tabs[i].state = TabState::Attached;
        group.active = Some(i);
        self.fix_active(app);
        true
    }

    /// Reorders an `Attached` tab within the app's attached slots (`0..attached_count`),
    /// preserving `group.active` on the same HWND and leaving `Detached` tabs untouched.
    pub fn reorder_attached(
        &mut self,
        app: AppKind,
        from_attached: usize,
        to_attached: usize,
    ) -> bool {
        let Some(group) = self.group_mut(app) else {
            return false;
        };
        let attached_indices: Vec<usize> = group
            .tabs
            .iter()
            .enumerate()
            .filter(|(_, t)| t.state == TabState::Attached)
            .map(|(i, _)| i)
            .collect();
        if from_attached >= attached_indices.len()
            || to_attached >= attached_indices.len()
            || from_attached == to_attached
        {
            return false;
        }
        let active_hwnd = group.active.and_then(|i| group.tabs.get(i)).map(|t| t.hwnd);
        let from_model_idx = attached_indices[from_attached];
        let moved = group.tabs.remove(from_model_idx);

        // Compute insertion point among the remaining tabs so `moved` lands at attached slot `to_attached`.
        let insert_idx = if to_attached == 0 {
            group
                .tabs
                .iter()
                .position(|t| t.state == TabState::Attached)
                .unwrap_or(0)
        } else {
            let mut seen = 0usize;
            let mut pos = group.tabs.len();
            for (idx, t) in group.tabs.iter().enumerate() {
                if t.state == TabState::Attached {
                    seen += 1;
                    if seen == to_attached {
                        pos = idx + 1;
                        break;
                    }
                }
            }
            pos
        };
        group.tabs.insert(insert_idx, moved);

        if let Some(hwnd) = active_hwnd {
            group.active = group.tabs.iter().position(|t| t.hwnd == hwnd);
        }
        true
    }

    pub fn group(&self, app: AppKind) -> Option<&Group> {
        self.groups.iter().find(|g| g.app == app)
    }

    pub fn group_mut(&mut self, app: AppKind) -> Option<&mut Group> {
        self.groups.iter_mut().find(|g| g.app == app)
    }

    pub fn app_of(&self, hwnd: Hwnd) -> Option<AppKind> {
        self.groups
            .iter()
            .find(|g| g.tabs.iter().any(|t| t.hwnd == hwnd))
            .map(|g| g.app)
    }

    pub fn tab(&self, hwnd: Hwnd) -> Option<&Tab> {
        self.groups
            .iter()
            .flat_map(|g| g.tabs.iter())
            .find(|t| t.hwnd == hwnd)
    }

    pub fn attached(&self, app: AppKind) -> impl Iterator<Item = &Tab> {
        self.group(app)
            .into_iter()
            .flat_map(|g| g.tabs.iter())
            .filter(|t| t.state == TabState::Attached)
    }

    /// Display text for every tab in the group (attached and detached), in
    /// order. A tab whose `path` is `Some` and equal to an earlier tab's path
    /// gets a `:N` suffix, N being its order of appearance among that path.
    pub fn display_titles(&self, app: AppKind) -> Vec<String> {
        let Some(group) = self.group(app) else {
            return Vec::new();
        };
        group
            .tabs
            .iter()
            .enumerate()
            .map(|(i, tab)| match &tab.path {
                Some(path) => {
                    let nth = group.tabs[..i]
                        .iter()
                        .filter(|t| t.path.as_ref() == Some(path))
                        .count()
                        + 1;
                    if nth == 1 {
                        tab.title.clone()
                    } else {
                        format!("{}:{}", tab.title, nth)
                    }
                }
                None => tab.title.clone(),
            })
            .collect()
    }

    /// Apps that currently have a group, in `AppKind::ALL` order.
    pub fn apps(&self) -> Vec<AppKind> {
        AppKind::ALL
            .into_iter()
            .filter(|a| self.group(*a).is_some())
            .collect()
    }

    fn tab_mut(&mut self, hwnd: Hwnd) -> Option<&mut Tab> {
        self.groups
            .iter_mut()
            .flat_map(|g| g.tabs.iter_mut())
            .find(|t| t.hwnd == hwnd)
    }

    /// Restores the invariant: `active` is `None` or an `Attached` tab. A valid
    /// `active` is kept; otherwise the nearest attached tab is chosen, looking
    /// right from the old position first, then left.
    fn fix_active(&mut self, app: AppKind) {
        let Some(group) = self.group_mut(app) else {
            return;
        };
        let attached = |i: usize| group.tabs[i].state == TabState::Attached;
        let len = group.tabs.len();
        let start = group.active.unwrap_or(0).min(len.saturating_sub(1));
        group.active = if len == 0 {
            None
        } else if group.active == Some(start) && attached(start) {
            Some(start)
        } else {
            (start..len)
                .find(|&i| attached(i))
                .or_else(|| (0..start).rev().find(|&i| attached(i)))
        };
    }
}

/// Where a document lives, for the tab hover card: the folder of a local or UNC path, or
/// just the host of a web (SharePoint / OneDrive) address. Empty when there is no folder.
pub fn location_label(path: &str) -> String {
    let p = path.trim();
    let lower = p.to_ascii_lowercase();
    if let Some(rest) = ["https://", "http://"]
        .iter()
        .find_map(|scheme| lower.starts_with(scheme).then(|| &p[scheme.len()..]))
    {
        return rest.split(['/', '?', '#']).next().unwrap_or("").to_string();
    }
    match p.rfind(['\\', '/']) {
        Some(0) | None => String::new(),
        Some(i) => {
            let dir = &p[..i];
            // "C:" alone reads badly: keep the root separator.
            if dir.len() == 2 && dir.ends_with(':') {
                p[..=i].to_string()
            } else {
                dir.to_string()
            }
        }
    }
}

#[cfg(test)]
mod tests {
    use super::*;

    #[test]
    fn location_label_is_the_folder_of_a_local_path() {
        assert_eq!(
            location_label(r"D:\Work\Reports\Q4.xlsx"),
            r"D:\Work\Reports"
        );
        assert_eq!(location_label(r"C:\Book1.xlsx"), "C:\\");
        assert_eq!(
            location_label("\\\\server\\share\\a.docx"),
            "\\\\server\\share"
        );
    }

    #[test]
    fn location_label_is_the_host_of_a_web_address() {
        assert_eq!(
            location_label("https://contoso.sharepoint.com/sites/x/Shared%20Documents/a.xlsx"),
            "contoso.sharepoint.com"
        );
        assert_eq!(
            location_label("HTTPS://d.docs.live.net/abc/b.docx"),
            "d.docs.live.net"
        );
    }

    #[test]
    fn location_label_is_empty_without_a_folder() {
        assert_eq!(location_label("Book1"), "");
        assert_eq!(location_label("  "), "");
    }

    fn tab(hwnd: Hwnd, title: &str, path: Option<&str>) -> Tab {
        Tab {
            hwnd,
            title: title.to_string(),
            path: path.map(str::to_string),
            original: WindowStyles {
                style: 0,
                ex_style: 0,
            },
            original_rect: Rect {
                left: 0,
                top: 0,
                right: 100,
                bottom: 100,
            },
            state: TabState::Attached,
        }
    }

    /// Word group with tabs hwnd 1..=n, titled "d1".."dn", no paths.
    fn word_model(n: isize) -> Model {
        let mut m = Model::new();
        for h in 1..=n {
            m.add(AppKind::Word, tab(h, &format!("d{h}"), None));
        }
        m
    }

    fn active(m: &Model) -> Option<usize> {
        m.group(AppKind::Word).unwrap().active
    }

    fn states(m: &Model) -> Vec<TabState> {
        m.group(AppKind::Word)
            .unwrap()
            .tabs
            .iter()
            .map(|t| t.state)
            .collect()
    }

    #[test]
    fn adding_the_first_tab_makes_it_active() {
        let m = word_model(1);
        assert_eq!(active(&m), Some(0));
    }

    #[test]
    fn adding_more_tabs_does_not_steal_activation() {
        let m = word_model(3);
        assert_eq!(active(&m), Some(0));
    }

    #[test]
    fn removing_the_active_tab_activates_its_right_neighbour() {
        let mut m = word_model(3);
        assert!(m.activate(2));
        assert_eq!(active(&m), Some(1));
        assert_eq!(m.remove(2).map(|t| t.hwnd), Some(2));
        assert_eq!(active(&m), Some(1));
        let g = m.group(AppKind::Word).unwrap();
        assert_eq!(g.tabs[1].hwnd, 3);
    }

    #[test]
    fn removing_the_last_tab_activates_the_left_neighbour() {
        let mut m = word_model(3);
        assert!(m.activate(3));
        assert_eq!(active(&m), Some(2));
        m.remove(3);
        assert_eq!(active(&m), Some(1));
    }

    #[test]
    fn removing_a_tab_left_of_active_keeps_the_same_tab_active() {
        let mut m = word_model(3);
        assert!(m.activate(3));
        m.remove(1);
        assert_eq!(active(&m), Some(1));
        let g = m.group(AppKind::Word).unwrap();
        assert_eq!(g.tabs[1].hwnd, 3);
    }

    #[test]
    fn removing_the_active_tab_skips_a_detached_right_neighbour() {
        // [1 attached][2 active][3 detached] -> remove 2 -> active is tab 1.
        let mut m = word_model(3);
        assert!(m.detach(3));
        assert!(m.activate(2));
        m.remove(2);
        assert_eq!(active(&m), Some(0));
    }

    #[test]
    fn removing_the_only_tab_drops_the_group() {
        let mut m = word_model(1);
        m.remove(1);
        assert!(m.group(AppKind::Word).is_none());
        assert!(m.apps().is_empty());
    }

    #[test]
    fn active_never_points_at_a_detached_tab() {
        let mut m = word_model(2);
        assert_eq!(active(&m), Some(0));
        assert!(m.detach(1));
        assert_eq!(active(&m), Some(1));
        assert_eq!(states(&m), vec![TabState::Detached, TabState::Attached]);
    }

    #[test]
    fn detaching_the_active_tab_falls_back_left_when_right_is_detached() {
        // [1 attached][2 active][3 detached] -> detach 2 -> active is tab 1.
        let mut m = word_model(3);
        assert!(m.detach(3));
        assert!(m.activate(2));
        assert!(m.detach(2));
        assert_eq!(active(&m), Some(0));
    }

    #[test]
    fn detaching_the_only_attached_tab_leaves_no_active() {
        let mut m = word_model(1);
        assert!(m.detach(1));
        assert_eq!(active(&m), None);
        assert!(m.group(AppKind::Word).is_some());
        assert_eq!(m.tab(1).unwrap().state, TabState::Detached);
    }

    #[test]
    fn detach_of_unknown_or_already_detached_tab_returns_false() {
        let mut m = word_model(2);
        assert!(!m.detach(999));
        assert!(m.detach(1));
        assert!(!m.detach(1));
        assert_eq!(active(&m), Some(1));
    }

    #[test]
    fn reattach_puts_the_tab_back_and_activates_it() {
        let mut m = word_model(2);
        assert!(m.detach(1));
        assert_eq!(active(&m), Some(1));
        assert!(m.reattach(1));
        assert_eq!(m.tab(1).unwrap().state, TabState::Attached);
        assert_eq!(active(&m), Some(0));
    }

    #[test]
    fn reattach_after_detaching_the_only_tab_restores_active() {
        let mut m = word_model(1);
        m.detach(1);
        assert!(m.reattach(1));
        assert_eq!(active(&m), Some(0));
    }

    #[test]
    fn reattach_of_unknown_or_attached_tab_returns_false() {
        let mut m = word_model(2);
        assert!(!m.reattach(999));
        assert!(!m.reattach(2));
        assert_eq!(active(&m), Some(0));
    }

    #[test]
    fn remove_is_idempotent_for_an_unknown_hwnd() {
        let mut m = word_model(2);
        assert!(m.remove(999).is_none());
        assert_eq!(m.group(AppKind::Word).unwrap().tabs.len(), 2);
        assert_eq!(active(&m), Some(0));
    }

    #[test]
    fn activate_with_unknown_hwnd_returns_false_and_changes_nothing() {
        let mut m = word_model(2);
        assert!(m.activate(2));
        assert!(!m.activate(999));
        assert_eq!(active(&m), Some(1));
    }

    #[test]
    fn activate_on_a_detached_tab_returns_false_and_keeps_active() {
        let mut m = word_model(3);
        assert!(m.detach(3));
        assert!(m.activate(2));
        assert!(!m.activate(3));
        assert_eq!(active(&m), Some(1));
        assert_eq!(m.tab(3).unwrap().state, TabState::Detached);
    }

    #[test]
    fn add_is_idempotent_on_hwnd() {
        let mut m = Model::new();
        m.add(AppKind::Word, tab(1, "a", None));
        m.add(AppKind::Word, tab(1, "a", None));
        assert_eq!(m.group(AppKind::Word).unwrap().tabs.len(), 1);
    }

    #[test]
    fn add_ignores_an_hwnd_already_in_another_group() {
        let mut m = Model::new();
        m.add(AppKind::Word, tab(1, "a", None));
        m.add(AppKind::Excel, tab(1, "a", None));
        assert!(m.group(AppKind::Excel).is_none());
        assert_eq!(m.app_of(1), Some(AppKind::Word));
    }

    #[test]
    fn apps_follow_the_fixed_app_order() {
        let mut m = Model::new();
        m.add(AppKind::PowerPoint, tab(1, "p", None));
        m.add(AppKind::Word, tab(2, "w", None));
        assert_eq!(m.apps(), vec![AppKind::Word, AppKind::PowerPoint]);
    }

    #[test]
    fn lookups_find_tabs_across_groups() {
        let mut m = Model::new();
        m.add(AppKind::Word, tab(1, "w", None));
        m.add(AppKind::Excel, tab(2, "x", None));
        assert_eq!(m.app_of(2), Some(AppKind::Excel));
        assert_eq!(m.tab(2).unwrap().title, "x");
        assert_eq!(m.app_of(999), None);
        assert!(m.tab(999).is_none());
    }

    #[test]
    fn attached_lists_only_attached_tabs_of_that_app() {
        let mut m = word_model(3);
        m.add(AppKind::Excel, tab(10, "x", None));
        m.detach(2);
        let hs: Vec<Hwnd> = m.attached(AppKind::Word).map(|t| t.hwnd).collect();
        assert_eq!(hs, vec![1, 3]);
        assert_eq!(m.attached(AppKind::PowerPoint).count(), 0);
    }

    #[test]
    fn two_windows_of_one_document_get_numbered_titles() {
        let mut m = Model::new();
        let p = Some("C:\\a\\Bao cao.docx");
        m.add(AppKind::Word, tab(1, "Bao cao.docx", p));
        m.add(AppKind::Word, tab(2, "Bao cao.docx", p));
        assert_eq!(
            m.display_titles(AppKind::Word),
            vec!["Bao cao.docx", "Bao cao.docx:2"]
        );
    }

    #[test]
    fn numbering_keys_off_path_not_title() {
        let mut m = Model::new();
        // Same title, different documents: not numbered.
        m.add(
            AppKind::Word,
            tab(1, "Bao cao.docx", Some("C:\\a\\Bao cao.docx")),
        );
        m.add(
            AppKind::Word,
            tab(2, "Bao cao.docx", Some("C:\\b\\Bao cao.docx")),
        );
        // Same path, different titles: still numbered, on its own title.
        m.add(AppKind::Word, tab(3, "x", Some("C:\\c\\x.docx")));
        m.add(AppKind::Word, tab(4, "y", Some("C:\\c\\x.docx")));
        m.add(AppKind::Word, tab(5, "z", Some("C:\\c\\x.docx")));
        assert_eq!(
            m.display_titles(AppKind::Word),
            vec!["Bao cao.docx", "Bao cao.docx", "x", "y:2", "z:3"]
        );
    }

    #[test]
    fn display_titles_include_detached_tabs_in_order() {
        let mut m = Model::new();
        let p = Some("C:\\a\\r.docx");
        m.add(AppKind::Word, tab(1, "r.docx", p));
        m.add(AppKind::Word, tab(2, "other", None));
        m.add(AppKind::Word, tab(3, "r.docx", p));
        m.detach(1);
        assert_eq!(
            m.display_titles(AppKind::Word),
            vec!["r.docx", "other", "r.docx:2"]
        );
    }

    #[test]
    fn two_windows_of_one_document_are_independent() {
        let mut m = Model::new();
        let p = Some("C:\\a\\Bao cao.docx");
        m.add(AppKind::Word, tab(1, "Bao cao.docx", p));
        m.add(AppKind::Word, tab(2, "Bao cao.docx", p));
        assert!(m.remove(1).is_some());
        assert_eq!(m.display_titles(AppKind::Word), vec!["Bao cao.docx"]);
        assert_eq!(m.tab(2).unwrap().state, TabState::Attached);
        assert_eq!(active(&m), Some(0));
    }

    #[test]
    fn tabs_without_a_path_are_never_numbered() {
        let mut m = Model::new();
        m.add(AppKind::Word, tab(1, "Document1", None));
        m.add(AppKind::Word, tab(2, "Document2", None));
        m.add(AppKind::Word, tab(3, "Document1", None));
        assert_eq!(
            m.display_titles(AppKind::Word),
            vec!["Document1", "Document2", "Document1"]
        );
    }

    #[test]
    fn is_empty_tracks_group_presence() {
        let mut m = Model::new();
        assert!(m.is_empty());
        m.add(AppKind::Word, tab(1, "Document1", None));
        assert!(!m.is_empty());
        m.remove(1);
        assert!(m.is_empty());
    }

    #[test]
    fn reorder_attached_moves_tabs_and_preserves_active_and_detached() {
        let mut m = Model::new();
        m.add(AppKind::Word, tab(1, "A", None));
        m.add(AppKind::Word, tab(2, "B", None));
        m.add(AppKind::Word, tab(3, "C", None));
        m.add(AppKind::Word, tab(4, "D", None));
        m.detach(2); // detached tab sits at model index 1; attached order is [1(A), 3(C), 4(D)]
        m.activate(3); // active is hwnd 3

        // Move C (attached 1) -> front (attached 0): attached order becomes [3(C), 1(A), 4(D)]
        assert!(m.reorder_attached(AppKind::Word, 1, 0));
        let attached_hwnds: Vec<Hwnd> = m.attached(AppKind::Word).map(|t| t.hwnd).collect();
        assert_eq!(attached_hwnds, vec![3, 1, 4]);
        let g = m.group(AppKind::Word).unwrap();
        assert_eq!(g.tabs[g.active.unwrap()].hwnd, 3);

        // Move C (attached 0) -> end (attached 2): attached order becomes [1(A), 4(D), 3(C)]
        assert!(m.reorder_attached(AppKind::Word, 0, 2));
        let attached_hwnds: Vec<Hwnd> = m.attached(AppKind::Word).map(|t| t.hwnd).collect();
        assert_eq!(attached_hwnds, vec![1, 4, 3]);
        let g = m.group(AppKind::Word).unwrap();
        assert_eq!(g.tabs[g.active.unwrap()].hwnd, 3);
        assert_eq!(m.tab(2).unwrap().state, TabState::Detached);

        // Out-of-bounds and no-op return false
        assert!(!m.reorder_attached(AppKind::Word, 1, 1));
        assert!(!m.reorder_attached(AppKind::Word, 0, 3));
        assert!(!m.reorder_attached(AppKind::Excel, 0, 1));
    }
}
