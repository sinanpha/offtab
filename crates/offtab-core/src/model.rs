//! In-memory tab model: any number of tab groups per application (like Chrome windows),
//! each with the invariant that `active` is `None` only when the group is empty (it never is
//! for long: an emptied group is dropped). Groups are named by a stable `GroupId`.
//! No Win32 types: windows are identified by a plain `isize` handle value.

use crate::app::AppKind;
use crate::layout::Rect;
use crate::style::WindowStyles;

pub type Hwnd = isize;

/// Stable name of one tab group (one strip window). Never reused within a run.
#[derive(Clone, Copy, PartialEq, Eq, PartialOrd, Ord, Hash, Debug)]
pub struct GroupId(pub u32);

#[derive(Clone, PartialEq, Eq, Debug)]
pub struct Tab {
    pub hwnd: Hwnd,
    pub title: String,
    pub path: Option<String>,
    pub original: WindowStyles,
    pub original_rect: Rect,
}

#[derive(Clone, PartialEq, Eq, Debug)]
pub struct Group {
    pub id: GroupId,
    pub app: AppKind,
    pub tabs: Vec<Tab>,
    pub active: Option<usize>,
    pub geometry: Option<Rect>,
    pub maximized: bool,
}

#[derive(Default, Debug)]
pub struct Model {
    groups: Vec<Group>,
    next_id: u32,
    /// Most recently used first; holds exactly the ids in `groups`.
    mru: Vec<GroupId>,
}

impl Model {
    pub fn new() -> Self {
        Self::default()
    }

    pub fn is_empty(&self) -> bool {
        self.groups.is_empty()
    }

    /// Adds a tab to the app's most recently used group, creating the app's first group if
    /// needed. Returns that group, or `None` (changing nothing) if `hwnd` is already known.
    pub fn add(&mut self, app: AppKind, tab: Tab) -> Option<GroupId> {
        if self.tab(tab.hwnd).is_some() {
            return None;
        }
        let gid = match self.recent_group(app) {
            Some(g) => g,
            None => self.new_group(app),
        };
        let group = self.group_mut(gid)?;
        group.tabs.push(tab);
        Self::fix_active(group);
        Some(gid)
    }

    /// Adds a tab to group `gid` (the one whose `+` the user clicked), whatever group was used
    /// last. Falls back to `add` when `gid` is gone or belongs to another app. `None` (changing
    /// nothing) if `hwnd` is already known.
    pub fn add_to(&mut self, gid: GroupId, app: AppKind, tab: Tab) -> Option<GroupId> {
        if self.tab(tab.hwnd).is_some() {
            return None;
        }
        if !self.group(gid).is_some_and(|g| g.app == app) {
            return self.add(app, tab);
        }
        let group = self.group_mut(gid)?;
        group.tabs.push(tab);
        Self::fix_active(group);
        Some(gid)
    }

    /// Removes the tab. Removing a group's last tab drops the group.
    pub fn remove(&mut self, hwnd: Hwnd) -> Option<Tab> {
        let gid = self.group_of(hwnd)?;
        let group = self.group_mut(gid)?;
        let index = group.tabs.iter().position(|t| t.hwnd == hwnd)?;
        let tab = group.tabs.remove(index);
        // Keep the same tab active when a tab to its left disappears; when the active tab
        // itself disappears, `active` now names its right neighbour.
        if let Some(a) = group.active {
            if index < a {
                group.active = Some(a - 1);
            }
        }
        Self::fix_active(group);
        self.drop_if_empty(gid);
        Some(tab)
    }

    /// Makes the tab the active one of its group. `false` (changing nothing) if unknown.
    pub fn activate(&mut self, hwnd: Hwnd) -> bool {
        let Some(gid) = self.group_of(hwnd) else {
            return false;
        };
        let Some(group) = self.group_mut(gid) else {
            return false;
        };
        group.active = group.tabs.iter().position(|t| t.hwnd == hwnd);
        true
    }

    /// Moves the tab into a new group of the same app (a torn-off window). `None` when the
    /// tab is unknown or is already alone in its group.
    pub fn split_off(&mut self, hwnd: Hwnd) -> Option<GroupId> {
        let from = self.group_of(hwnd)?;
        let group = self.group(from)?;
        if group.tabs.len() < 2 {
            return None;
        }
        let app = group.app;
        let to = self.new_group(app);
        if !self.move_tab(hwnd, to, 0) {
            self.drop_if_empty(to);
            return None;
        }
        Some(to)
    }

    /// Moves the tab to `index` (clamped) of group `to`, which must belong to the same app.
    /// Across groups the tab becomes active in `to` and an emptied source group is dropped;
    /// within a group the active tab stays the same.
    pub fn move_tab(&mut self, hwnd: Hwnd, to: GroupId, index: usize) -> bool {
        let Some(from) = self.group_of(hwnd) else {
            return false;
        };
        let (Some(from_app), Some(to_app)) = (
            self.group(from).map(|g| g.app),
            self.group(to).map(|g| g.app),
        ) else {
            return false;
        };
        if from_app != to_app {
            return false;
        }
        if from == to {
            let Some(group) = self.group(to) else {
                return false;
            };
            let Some(pos) = group.tabs.iter().position(|t| t.hwnd == hwnd) else {
                return false;
            };
            let last = group.tabs.len() - 1;
            return self.reorder(to, pos, index.min(last)) || pos == index.min(last);
        }
        let Some(tab) = self.take_tab(from, hwnd) else {
            return false;
        };
        let Some(group) = self.group_mut(to) else {
            return false;
        };
        let at = index.min(group.tabs.len());
        group.tabs.insert(at, tab);
        group.active = Some(at);
        self.drop_if_empty(from);
        true
    }

    /// Appends every tab of `from` to `into` (same app), keeping `into`'s active tab, and
    /// drops `from`.
    pub fn merge_group(&mut self, from: GroupId, into: GroupId) -> bool {
        if from == into {
            return false;
        }
        match (self.group(from), self.group(into)) {
            (Some(a), Some(b)) if a.app == b.app => {}
            _ => return false,
        }
        let Some(pos) = self.groups.iter().position(|g| g.id == from) else {
            return false;
        };
        let moved = self.groups.remove(pos);
        self.mru.retain(|&g| g != from);
        let Some(group) = self.group_mut(into) else {
            return false;
        };
        group.tabs.extend(moved.tabs);
        Self::fix_active(group);
        true
    }

    /// Moves the tab at strip position `from` to `to` within group `gid`, keeping the
    /// active tab the same.
    pub fn reorder(&mut self, gid: GroupId, from: usize, to: usize) -> bool {
        let Some(group) = self.group_mut(gid) else {
            return false;
        };
        let len = group.tabs.len();
        if from >= len || to >= len || from == to {
            return false;
        }
        let active_hwnd = group.active.and_then(|i| group.tabs.get(i)).map(|t| t.hwnd);
        let moved = group.tabs.remove(from);
        group.tabs.insert(to, moved);
        if let Some(h) = active_hwnd {
            group.active = group.tabs.iter().position(|t| t.hwnd == h);
        }
        true
    }

    pub fn group(&self, gid: GroupId) -> Option<&Group> {
        self.groups.iter().find(|g| g.id == gid)
    }

    pub fn group_mut(&mut self, gid: GroupId) -> Option<&mut Group> {
        self.groups.iter_mut().find(|g| g.id == gid)
    }

    pub fn group_of(&self, hwnd: Hwnd) -> Option<GroupId> {
        self.groups
            .iter()
            .find(|g| g.tabs.iter().any(|t| t.hwnd == hwnd))
            .map(|g| g.id)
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

    pub fn tab_mut(&mut self, hwnd: Hwnd) -> Option<&mut Tab> {
        self.groups
            .iter_mut()
            .flat_map(|g| g.tabs.iter_mut())
            .find(|t| t.hwnd == hwnd)
    }

    /// The app's groups, oldest first.
    pub fn groups_of(&self, app: AppKind) -> Vec<GroupId> {
        self.groups
            .iter()
            .filter(|g| g.app == app)
            .map(|g| g.id)
            .collect()
    }

    /// Every group, oldest first.
    pub fn group_ids(&self) -> Vec<GroupId> {
        self.groups.iter().map(|g| g.id).collect()
    }

    /// Marks the group as the most recently used one (it receives new documents of its app).
    pub fn touch(&mut self, gid: GroupId) {
        if self.mru.contains(&gid) {
            self.mru.retain(|&g| g != gid);
            self.mru.insert(0, gid);
        }
    }

    /// The app's most recently used group.
    pub fn recent_group(&self, app: AppKind) -> Option<GroupId> {
        self.mru
            .iter()
            .copied()
            .find(|&g| self.group(g).is_some_and(|gr| gr.app == app))
    }

    /// Display text for every tab of the group, in strip order. A tab whose `path` is `Some`
    /// and equal to an earlier tab's path gets a `:N` suffix, N being its order of appearance
    /// among that path.
    pub fn display_titles(&self, gid: GroupId) -> Vec<String> {
        let Some(group) = self.group(gid) else {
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

    fn new_group(&mut self, app: AppKind) -> GroupId {
        self.next_id += 1;
        let id = GroupId(self.next_id);
        self.groups.push(Group {
            id,
            app,
            tabs: Vec::new(),
            active: None,
            geometry: None,
            maximized: false,
        });
        self.mru.insert(0, id);
        id
    }

    fn take_tab(&mut self, gid: GroupId, hwnd: Hwnd) -> Option<Tab> {
        let group = self.group_mut(gid)?;
        let index = group.tabs.iter().position(|t| t.hwnd == hwnd)?;
        let tab = group.tabs.remove(index);
        if let Some(a) = group.active {
            if index < a {
                group.active = Some(a - 1);
            }
        }
        Self::fix_active(group);
        Some(tab)
    }

    fn drop_if_empty(&mut self, gid: GroupId) {
        if self.group(gid).is_some_and(|g| g.tabs.is_empty()) {
            self.groups.retain(|g| g.id != gid);
            self.mru.retain(|&g| g != gid);
        }
    }

    /// Restores the invariant: `active` names a tab whenever the group has one. A position
    /// past the end (the last tab went away) falls back to the new last tab.
    fn fix_active(group: &mut Group) {
        let len = group.tabs.len();
        group.active = if len == 0 {
            None
        } else {
            Some(group.active.unwrap_or(0).min(len - 1))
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
    fn add_to_puts_the_tab_in_the_named_group_even_when_another_was_used_last() {
        let mut m = Model::new();
        let g1 = m.add(AppKind::Word, tab(1, "A", None)).unwrap();
        m.add(AppKind::Word, tab(2, "B", None)).unwrap();
        let g2 = m.split_off(2).unwrap();
        m.touch(g2);
        assert_eq!(m.add_to(g1, AppKind::Word, tab(3, "New", None)), Some(g1));
        assert_eq!(m.group_of(3), Some(g1));
        assert_eq!(m.recent_group(AppKind::Word), Some(g2));
    }

    #[test]
    fn add_to_a_gone_or_other_app_group_falls_back_to_the_recent_one() {
        let mut m = Model::new();
        let word = m.add(AppKind::Word, tab(1, "A", None)).unwrap();
        let excel = m.add(AppKind::Excel, tab(2, "Book1", None)).unwrap();
        assert_eq!(
            m.add_to(excel, AppKind::Word, tab(3, "New", None)),
            Some(word)
        );
        m.remove(2);
        assert_eq!(
            m.add_to(excel, AppKind::Word, tab(4, "New", None)),
            Some(word)
        );
        // A known window is never added twice.
        assert_eq!(m.add_to(word, AppKind::Word, tab(3, "Again", None)), None);
    }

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
        }
    }

    /// Word group with tabs hwnd 1..=n, titled "d1".."dn", no paths.
    fn word_model(n: isize) -> (Model, GroupId) {
        let mut m = Model::new();
        let mut g = None;
        for h in 1..=n {
            g = m.add(AppKind::Word, tab(h, &format!("d{h}"), None));
        }
        (m, g.unwrap())
    }

    fn active(m: &Model, g: GroupId) -> Option<usize> {
        m.group(g).unwrap().active
    }

    fn hwnds(m: &Model, g: GroupId) -> Vec<Hwnd> {
        m.group(g).unwrap().tabs.iter().map(|t| t.hwnd).collect()
    }

    fn active_hwnd(m: &Model, g: GroupId) -> Option<Hwnd> {
        let gr = m.group(g)?;
        gr.active.map(|i| gr.tabs[i].hwnd)
    }

    #[test]
    fn adding_the_first_tab_makes_it_active() {
        let (m, g) = word_model(1);
        assert_eq!(active(&m, g), Some(0));
    }

    #[test]
    fn adding_more_tabs_does_not_steal_activation() {
        let (m, g) = word_model(3);
        assert_eq!(active(&m, g), Some(0));
    }

    #[test]
    fn removing_the_active_tab_activates_its_right_neighbour() {
        let (mut m, g) = word_model(3);
        assert!(m.activate(2));
        assert_eq!(m.remove(2).map(|t| t.hwnd), Some(2));
        assert_eq!(active_hwnd(&m, g), Some(3));
    }

    #[test]
    fn removing_the_last_tab_activates_the_left_neighbour() {
        let (mut m, g) = word_model(3);
        assert!(m.activate(3));
        m.remove(3);
        assert_eq!(active(&m, g), Some(1));
    }

    #[test]
    fn removing_a_tab_left_of_active_keeps_the_same_tab_active() {
        let (mut m, g) = word_model(3);
        assert!(m.activate(3));
        m.remove(1);
        assert_eq!(active_hwnd(&m, g), Some(3));
    }

    #[test]
    fn removing_the_only_tab_drops_the_group() {
        let (mut m, g) = word_model(1);
        m.remove(1);
        assert!(m.group(g).is_none());
        assert!(m.groups_of(AppKind::Word).is_empty());
        assert!(m.is_empty());
    }

    #[test]
    fn remove_is_idempotent_for_an_unknown_hwnd() {
        let (mut m, g) = word_model(2);
        assert!(m.remove(999).is_none());
        assert_eq!(hwnds(&m, g), vec![1, 2]);
    }

    #[test]
    fn activate_with_unknown_hwnd_returns_false_and_changes_nothing() {
        let (mut m, g) = word_model(2);
        assert!(m.activate(2));
        assert!(!m.activate(999));
        assert_eq!(active(&m, g), Some(1));
    }

    #[test]
    fn add_is_idempotent_on_hwnd() {
        let (mut m, g) = word_model(1);
        assert_eq!(m.add(AppKind::Word, tab(1, "a", None)), None);
        assert_eq!(hwnds(&m, g), vec![1]);
    }

    #[test]
    fn add_ignores_an_hwnd_already_in_another_group() {
        let (mut m, _) = word_model(1);
        assert_eq!(m.add(AppKind::Excel, tab(1, "a", None)), None);
        assert!(m.groups_of(AppKind::Excel).is_empty());
        assert_eq!(m.app_of(1), Some(AppKind::Word));
    }

    #[test]
    fn lookups_find_tabs_across_groups() {
        let mut m = Model::new();
        let w = m.add(AppKind::Word, tab(1, "w", None)).unwrap();
        let x = m.add(AppKind::Excel, tab(2, "x", None)).unwrap();
        assert_ne!(w, x);
        assert_eq!(m.app_of(2), Some(AppKind::Excel));
        assert_eq!(m.group_of(2), Some(x));
        assert_eq!(m.group_of(1), Some(w));
        assert_eq!(m.tab(2).unwrap().title, "x");
        assert_eq!(m.app_of(999), None);
        assert_eq!(m.group_of(999), None);
        assert_eq!(m.group_ids(), vec![w, x]);
    }

    #[test]
    fn add_goes_to_the_most_recently_used_group_of_the_app() {
        let (mut m, g1) = word_model(2);
        let g2 = m.split_off(2).unwrap();
        m.touch(g1);
        assert_eq!(m.add(AppKind::Word, tab(3, "c", None)), Some(g1));
        m.touch(g2);
        assert_eq!(m.recent_group(AppKind::Word), Some(g2));
        assert_eq!(m.add(AppKind::Word, tab(4, "d", None)), Some(g2));
        let x = m.add(AppKind::Excel, tab(10, "x", None)).unwrap();
        assert!(x != g1 && x != g2);
        assert_eq!(hwnds(&m, g1), vec![1, 3]);
        assert_eq!(hwnds(&m, g2), vec![2, 4]);
        assert_eq!(m.groups_of(AppKind::Word), vec![g1, g2]);
    }

    #[test]
    fn split_off_creates_a_group_and_refuses_a_lone_tab() {
        let (mut m, g1) = word_model(3);
        assert!(m.activate(2));
        let g2 = m.split_off(2).unwrap();
        assert_eq!(hwnds(&m, g1), vec![1, 3]);
        assert_eq!(active_hwnd(&m, g1), Some(3));
        assert_eq!(hwnds(&m, g2), vec![2]);
        assert_eq!(active(&m, g2), Some(0));
        assert_eq!(m.group(g2).unwrap().app, AppKind::Word);
        assert_eq!(m.split_off(2), None);
        assert_eq!(m.split_off(999), None);
    }

    #[test]
    fn move_tab_between_groups_drops_the_emptied_group() {
        let (mut m, g1) = word_model(3);
        let g2 = m.split_off(3).unwrap();
        assert!(m.move_tab(3, g1, 1));
        assert_eq!(hwnds(&m, g1), vec![1, 3, 2]);
        assert_eq!(active_hwnd(&m, g1), Some(3));
        assert!(m.group(g2).is_none());
        assert_eq!(m.groups_of(AppKind::Word), vec![g1]);
        assert_eq!(m.recent_group(AppKind::Word), Some(g1));
    }

    #[test]
    fn move_tab_clamps_the_index_and_reorders_within_a_group() {
        let (mut m, g1) = word_model(3);
        assert!(m.activate(2));
        assert!(m.move_tab(1, g1, 99));
        assert_eq!(hwnds(&m, g1), vec![2, 3, 1]);
        assert_eq!(
            active_hwnd(&m, g1),
            Some(2),
            "moving within a group keeps the active tab"
        );
    }

    #[test]
    fn reorder_moves_a_tab_and_keeps_the_active_one() {
        let (mut m, g) = word_model(4);
        assert!(m.activate(3));
        assert!(m.reorder(g, 2, 0));
        assert_eq!(hwnds(&m, g), vec![3, 1, 2, 4]);
        assert_eq!(active_hwnd(&m, g), Some(3));
        assert!(m.reorder(g, 0, 3));
        assert_eq!(hwnds(&m, g), vec![1, 2, 4, 3]);
        assert!(!m.reorder(g, 1, 1));
        assert!(!m.reorder(g, 0, 4));
        assert!(!m.reorder(GroupId(999), 0, 1));
    }

    #[test]
    fn merge_group_appends_and_keeps_the_target_active() {
        let (mut m, g1) = word_model(4);
        let g2 = m.split_off(3).unwrap();
        assert!(m.move_tab(4, g2, 1));
        assert!(m.activate(2));
        assert!(m.merge_group(g2, g1));
        assert_eq!(hwnds(&m, g1), vec![1, 2, 3, 4]);
        assert_eq!(active_hwnd(&m, g1), Some(2));
        assert!(m.group(g2).is_none());
        assert!(!m.merge_group(g1, g1));
    }

    #[test]
    fn removing_the_last_tab_drops_the_group_and_its_mru_entry() {
        let (mut m, g1) = word_model(2);
        let g2 = m.split_off(2).unwrap();
        m.touch(g2);
        m.remove(2);
        assert!(m.group(g2).is_none());
        assert_eq!(m.recent_group(AppKind::Word), Some(g1));
    }

    #[test]
    fn cross_app_moves_are_refused() {
        let (mut m, g1) = word_model(1);
        let x = m.add(AppKind::Excel, tab(10, "x", None)).unwrap();
        assert!(!m.move_tab(10, g1, 0));
        assert!(!m.merge_group(x, g1));
        assert_eq!(m.group_of(10), Some(x));
    }

    #[test]
    fn two_windows_of_one_document_get_numbered_titles() {
        let mut m = Model::new();
        let p = Some("C:\\a\\Bao cao.docx");
        let g = m.add(AppKind::Word, tab(1, "Bao cao.docx", p)).unwrap();
        m.add(AppKind::Word, tab(2, "Bao cao.docx", p));
        assert_eq!(m.display_titles(g), vec!["Bao cao.docx", "Bao cao.docx:2"]);
    }

    #[test]
    fn numbering_keys_off_path_not_title() {
        let mut m = Model::new();
        // Same title, different documents: not numbered.
        let g = m
            .add(
                AppKind::Word,
                tab(1, "Bao cao.docx", Some("C:\\a\\Bao cao.docx")),
            )
            .unwrap();
        m.add(
            AppKind::Word,
            tab(2, "Bao cao.docx", Some("C:\\b\\Bao cao.docx")),
        );
        // Same path, different titles: still numbered, on its own title.
        m.add(AppKind::Word, tab(3, "x", Some("C:\\c\\x.docx")));
        m.add(AppKind::Word, tab(4, "y", Some("C:\\c\\x.docx")));
        m.add(AppKind::Word, tab(5, "z", Some("C:\\c\\x.docx")));
        assert_eq!(
            m.display_titles(g),
            vec!["Bao cao.docx", "Bao cao.docx", "x", "y:2", "z:3"]
        );
    }

    #[test]
    fn two_windows_of_one_document_are_independent() {
        let mut m = Model::new();
        let p = Some("C:\\a\\Bao cao.docx");
        let g = m.add(AppKind::Word, tab(1, "Bao cao.docx", p)).unwrap();
        m.add(AppKind::Word, tab(2, "Bao cao.docx", p));
        assert!(m.remove(1).is_some());
        assert_eq!(m.display_titles(g), vec!["Bao cao.docx"]);
        assert_eq!(active(&m, g), Some(0));
    }

    #[test]
    fn tabs_without_a_path_are_never_numbered() {
        let mut m = Model::new();
        let g = m.add(AppKind::Word, tab(1, "Document1", None)).unwrap();
        m.add(AppKind::Word, tab(2, "Document2", None));
        m.add(AppKind::Word, tab(3, "Document1", None));
        assert_eq!(
            m.display_titles(g),
            vec!["Document1", "Document2", "Document1"]
        );
    }
}
