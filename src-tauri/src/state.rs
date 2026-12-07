use super::*;

#[derive(Deserialize)]
pub struct FilterCriterion {
    pub col: u32,
    pub values: Vec<String>,
}

/// One open workbook, and the windows that have a tab on it. The parsed book
/// is shared between them — every window reads the same file — and the last
/// window closing its tab is the one that lets it go.
pub struct Held {
    pub book: Book,
    pub owners: HashSet<String>,
}

/// Open workbooks, keyed by absolute path. Parsed sheets stay in memory so the
/// grid can page through them and search without re-reading the file.
#[derive(Default)]
pub struct Store(pub Mutex<HashMap<String, Held>>);

/// Shared, so the layout warmer can keep the store alive past the command that
/// started it. The lock is only ever held for short map operations.
pub type Shared = Arc<Store>;

/// The workbook this launch was handed by the system — the file behind
/// Explorer's "Open with" — taken by the front end once, when it mounts.
#[derive(Default)]
pub struct StartupFile(pub Mutex<Option<String>>);

/// The workbook a window was opened to show, keyed by its label. Taken the
/// same way as the launch file: once, when that window's front end mounts.
#[derive(Default)]
pub struct WindowFiles(pub Mutex<HashMap<String, String>>);

/// What the drag ghost window is carrying, so the little page it draws can
/// read it on the drag that made the window and on every one after.
#[derive(Clone, Serialize)]
pub struct DragGhostState {
    pub name: String,
    pub active: bool,
}

#[derive(Default)]
pub struct DragGhost(pub Mutex<Option<DragGhostState>>);

/// The label of the window that carries a dragged tab. It is under the pointer
/// but not a target: it ignores the pointer and is left out of the window
/// search, so the tab is dropped on what is visually behind it.
pub const GHOST_LABEL: &str = "drag-ghost";
/// Its size in logical pixels. Wide enough for a workbook name, with the chip
/// itself drawn centred in it, which is what keeps the pointer on the chip's
/// middle however long the name is.
pub const GHOST_WIDTH: f64 = 260.0;
pub const GHOST_HEIGHT: f64 = 40.0;
