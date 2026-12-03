mod cond;
mod drawing;
mod excel;
mod fonts;
mod formula;
mod layout;
mod numfmt;
mod update;

use std::collections::{HashMap, HashSet};
use std::io::{BufReader, Read};
use std::sync::atomic::{AtomicU64, Ordering};
use std::sync::{Arc, Mutex};

use excel::{Book, Cell, Hit, Matcher, ValueCount, WorkbookInfo};
use layout::SheetLayout;
use serde::{Deserialize, Serialize};
use tauri::{Emitter, Manager, State};

/// Distinct values returned for a filter dropdown.
const MAX_VALUES: usize = 1000;
/// Upper bound on rows a filter may return, to keep the IPC payload sane.
const MAX_FILTER_ROWS: usize = 200_000;

#[derive(Deserialize)]
struct FilterCriterion {
    col: u32,
    values: Vec<String>,
}

/// One open workbook, and the windows that have a tab on it. The parsed book
/// is shared between them — every window reads the same file — and the last
/// window closing its tab is the one that lets it go.
struct Held {
    book: Book,
    owners: HashSet<String>,
}

/// Open workbooks, keyed by absolute path. Parsed sheets stay in memory so the
/// grid can page through them and search without re-reading the file.
#[derive(Default)]
struct Store(Mutex<HashMap<String, Held>>);

/// Shared, so the layout warmer can keep the store alive past the command that
/// started it. The lock is only ever held for short map operations.
type Shared = Arc<Store>;

/// The workbook this launch was handed by the system — the file behind
/// Explorer's "Open with" — taken by the front end once, when it mounts.
#[derive(Default)]
struct StartupFile(Mutex<Option<String>>);

/// The workbook a window was opened to show, keyed by its label. Taken the
/// same way as the launch file: once, when that window's front end mounts.
#[derive(Default)]
struct WindowFiles(Mutex<HashMap<String, String>>);

/// What the drag ghost window is carrying, so the little page it draws can
/// read it on the drag that made the window and on every one after.
#[derive(Clone, Serialize)]
struct DragGhostState {
    name: String,
    active: bool,
}

#[derive(Default)]
struct DragGhost(Mutex<Option<DragGhostState>>);

/// The label of the window that carries a dragged tab. It is under the pointer
/// but not a target: it ignores the pointer and is left out of the window
/// search, so the tab is dropped on what is visually behind it.
const GHOST_LABEL: &str = "drag-ghost";
/// Its size in logical pixels. Wide enough for a workbook name, with the chip
/// itself drawn centred in it, which is what keeps the pointer on the chip's
/// middle however long the name is.
const GHOST_WIDTH: f64 = 260.0;
const GHOST_HEIGHT: f64 = 40.0;

/// Parses every sheet's layout ahead of time.
///
/// A 2.5 MB sheet is roughly 100 ms of XML to walk, a visible stall every time
/// the user switches to it. Doing the work up front costs nothing the user is
/// waiting on.
fn warm_layouts(store: Shared, path: String, names: Vec<String>) {
    let mut cache = layout::Cache::default();
    for name in names {
        {
            let books = store.0.lock().unwrap();
            match books.get(&path) {
                // Already parsed on demand, or the workbook was closed.
                Some(held) if held.book.has_layout(&name) => continue,
                Some(_) => {}
                None => return,
            }
        }
        let Ok(parsed) = layout::read_cached(&mut cache, &path, &name) else {
            continue;
        };
        if let Some(held) = store.0.lock().unwrap().get_mut(&path) {
            held.book.put_layout(name, parsed);
        }
    }
}

/// Every command here is declared `async` so that it runs on the thread pool
/// instead of on the thread that received it. Tauri dispatches a plain `fn`
/// inline (`run_invoke_handler` in `webview/mod.rs`), and the webview's messages
/// arrive on the main one, so a synchronous command holds the whole IPC up for
/// as long as it runs — a sheet's layout, a workbook-wide search or a screenful
/// of pictures is long enough to be felt.
#[tauri::command(async)]
fn open_workbook(path: String, window: tauri::WebviewWindow, store: State<'_, Shared>) -> Result<WorkbookInfo, String> {
    let book = excel::load(&path)?;
    let info = book.info.clone();
    {
        let label = window.label().to_owned();
        let mut books = store.0.lock().unwrap();
        match books.get_mut(&path) {
            Some(held) => {
                held.book = book;
                held.owners.insert(label);
            }
            None => {
                books.insert(
                    path.clone(),
                    Held {
                        book,
                        owners: HashSet::from([label]),
                    },
                );
            }
        }
    }

    let names: Vec<String> = info.sheets.iter().map(|sheet| sheet.name.clone()).collect();
    let shared = Arc::clone(&store);
    let warm = path.clone();
    std::thread::spawn(move || warm_layouts(shared, warm, names));

    Ok(info)
}

#[tauri::command(async)]
fn get_cells(
    path: String,
    sheet: String,
    row: u32,
    col: u32,
    rows: u32,
    cols: u32,
    store: State<'_, Shared>,
) -> Result<Vec<Vec<Cell>>, String> {
    let mut books = store.0.lock().unwrap();
    let held = books
        .get_mut(&path)
        .ok_or_else(|| format!("workbook not open: {path}"))?;
    held.book.cells(&sheet, row, col, rows, cols)
}

#[tauri::command(async)]
fn search_workbook(
    path: String,
    query: String,
    sheet: Option<String>,
    case_sensitive: bool,
    whole_cell: bool,
    regex: bool,
    store: State<'_, Shared>,
) -> Result<Vec<Hit>, String> {
    let books = store.0.lock().unwrap();
    let held = books.get(&path).ok_or_else(|| format!("workbook not open: {path}"))?;
    let matcher = Matcher::new(&query, case_sensitive, whole_cell, regex);
    Ok(held.book.search(sheet.as_deref(), &matcher))
}

#[tauri::command(async)]
fn sheet_layout(path: String, sheet: String, store: State<'_, Shared>) -> Result<SheetLayout, String> {
    let mut books = store.0.lock().unwrap();
    let held = books
        .get_mut(&path)
        .ok_or_else(|| format!("workbook not open: {path}"))?;
    held.book.layout(&sheet)
}

/// How this reader writes a short date — `yyyy/m/d` on a Japanese Windows,
/// `m/d/yyyy` on an American one. Excel's built-in short-date formats are drawn
/// in it rather than in any code the file carries, and only the webview knows
/// the reader's locale, so it sends the pattern once at startup.
///
/// Synchronous, unlike the rest: it stores a string, and it has to land before
/// the workbook that the next message opens is parsed — an `async` command
/// would go to the thread pool and could be overtaken.
#[tauri::command]
fn set_short_date(pattern: String) {
    layout::set_short_date(pattern);
}

/// The reader's language, for the built-in date ids 27–36 and 50–58 that carry
/// no code in the file — each language's Excel reads them its own way. Sent
/// once at startup, before any workbook is opened, like the short date.
#[tauri::command]
fn set_reader_locale(tag: String) {
    apply_reader_locale(&tag);
}

pub(crate) fn apply_reader_locale(tag: &str) {
    let locale = layout::reader_locale_from_tag(tag);
    layout::set_reader_locale(locale);
    numfmt::set_reader_locale(locale);
}

#[tauri::command(async)]
fn column_values(
    path: String,
    sheet: String,
    col: u32,
    first_row: u32,
    last_row: u32,
    criteria: Vec<FilterCriterion>,
    query: Option<String>,
    store: State<'_, Shared>,
) -> Result<Vec<ValueCount>, String> {
    let books = store.0.lock().unwrap();
    let held = books.get(&path).ok_or_else(|| format!("workbook not open: {path}"))?;
    let criteria: Vec<(u32, Vec<String>)> = criteria
        .into_iter()
        .map(|criterion| (criterion.col, criterion.values))
        .collect();
    held.book.column_values(
        &sheet,
        col,
        first_row,
        last_row,
        &criteria,
        query.as_deref(),
        MAX_VALUES,
    )
}

#[tauri::command(async)]
fn filter_rows(
    path: String,
    sheet: String,
    first_row: u32,
    last_row: u32,
    criteria: Vec<FilterCriterion>,
    store: State<'_, Shared>,
) -> Result<Vec<u32>, String> {
    let books = store.0.lock().unwrap();
    let held = books.get(&path).ok_or_else(|| format!("workbook not open: {path}"))?;
    let criteria: Vec<(u32, Vec<String>)> = criteria
        .into_iter()
        .map(|criterion| (criterion.col, criterion.values))
        .collect();
    held.book
        .filter_rows(&sheet, first_row, last_row, &criteria, MAX_FILTER_ROWS)
}

#[tauri::command(async)]
fn current_region(
    path: String,
    sheet: String,
    row: u32,
    col: u32,
    store: State<'_, Shared>,
) -> Result<excel::Block, String> {
    let books = store.0.lock().unwrap();
    let held = books.get(&path).ok_or_else(|| format!("workbook not open: {path}"))?;
    held.book.current_region(&sheet, row, col)
}

/// Where Ctrl+arrow lands: the edge of the run of filled cells in that
/// direction, or the nearest filled cell when the one it starts from is blank.
/// A null reply is nothing ahead at all, which the grid reads as the sheet's own
/// edge — the stored range stops at the last cell the file mentions.
#[tauri::command(async)]
fn edge_cell(
    path: String,
    sheet: String,
    row: u32,
    col: u32,
    dir: String,
    store: State<'_, Shared>,
) -> Result<Option<excel::CellPos>, String> {
    let books = store.0.lock().unwrap();
    let held = books.get(&path).ok_or_else(|| format!("workbook not open: {path}"))?;
    held.book.edge_cell(&sheet, row, col, &dir)
}

#[tauri::command(async)]
fn close_workbook(path: String, window: tauri::WebviewWindow, store: State<'_, Shared>) {
    let mut books = store.0.lock().unwrap();
    let Some(held) = books.get_mut(&path) else {
        return;
    };
    held.owners.remove(window.label());
    if held.owners.is_empty() {
        books.remove(&path);
    }
}

/// Drops a window's claim on every workbook, for one that went away without
/// closing its tabs — the window's own ×, or the app quitting.
fn release_window(store: &Shared, label: &str) {
    store.0.lock().unwrap().retain(|_, held| {
        held.owners.remove(label);
        !held.owners.is_empty()
    });
}

/// One level of a folder, for the file tree.
///
/// A level at a time rather than the whole tree: a root can be a checkout
/// hundreds of folders deep, and the tree only asks for a folder when the
/// reader opens it.
#[derive(serde::Serialize)]
#[serde(rename_all = "camelCase")]
struct DirEntry {
    name: String,
    path: String,
    dir: bool,
}

/// The extensions the reader can open. Mirrors `EXCEL_EXTENSIONS` on the
/// frontend: the tree lists folders beside these and nothing else, so a folder
/// full of `.svn` bookkeeping or lock files reads as what it is to this app.
const WORKBOOK_EXTENSIONS: [&str; 5] = ["xlsx", "xlsm", "xls", "xlsb", "ods"];

#[tauri::command(async)]
fn list_directory(path: String) -> Result<Vec<DirEntry>, String> {
    let entries = std::fs::read_dir(&path).map_err(|error| format!("{path} — {error}"))?;
    let mut out = Vec::new();
    for entry in entries.flatten() {
        let name = entry.file_name().to_string_lossy().into_owned();
        // `metadata` rather than `file_type`: a link to a folder should open
        // as one, and a link is not a folder to `file_type`.
        let Ok(meta) = entry.metadata() else {
            continue;
        };
        let dir = meta.is_dir();
        if !dir {
            let workbook = std::path::Path::new(&name)
                .extension()
                .and_then(|ext| ext.to_str())
                .is_some_and(|ext| WORKBOOK_EXTENSIONS.contains(&ext.to_ascii_lowercase().as_str()));
            if !workbook {
                continue;
            }
        }
        out.push(DirEntry {
            name,
            path: entry.path().to_string_lossy().into_owned(),
            dir,
        });
    }
    // Explorer's own order: folders first, then the workbooks, each by name.
    // A case-insensitive compare, so `Alpha` and `alpha` sit together.
    out.sort_by(|a, b| {
        b.dir
            .cmp(&a.dir)
            .then_with(|| a.name.to_lowercase().cmp(&b.name.to_lowercase()))
    });
    Ok(out)
}

/// How much of a root one file-name search walks before it stops: enough to
/// cover a checkout, near enough nothing that a root pointed at by mistake
/// cannot hold the reader waiting.
const MAX_SEARCH_DIRS: usize = 5_000;
const MAX_SEARCH_RESULTS: usize = 200;
const MAX_SEARCH_DEPTH: usize = 12;

/// One workbook a folder search found.
#[derive(serde::Serialize)]
#[serde(rename_all = "camelCase")]
struct FoundFile {
    name: String,
    path: String,
    /// The root the search reached it under.
    root: String,
    /// The folder it sits in, relative to that root.
    folder: String,
}

/// Finds workbooks by name under the given roots.
///
/// The tree lists a folder only once it is opened, so it cannot help find a
/// workbook three levels down. This walks instead, past the dot-folders a
/// working copy keeps its bookkeeping in, and gives up at a fixed number of
/// folders and results rather than walking however large the root turns out
/// to be.
#[tauri::command(async)]
fn search_tree(roots: Vec<String>, query: String) -> Vec<FoundFile> {
    let needle = query.trim().to_lowercase();
    let mut out = Vec::new();
    if needle.is_empty() {
        return out;
    }
    let mut budget = MAX_SEARCH_DIRS;
    for root in &roots {
        walk_workbooks(
            std::path::Path::new(root),
            std::path::Path::new(root),
            &needle,
            0,
            &mut budget,
            &mut out,
        );
        if budget == 0 || out.len() >= MAX_SEARCH_RESULTS {
            break;
        }
    }
    // Grouped by the folder they sit in, which is what a result row shows
    // after the name, then by name — the order the tree itself would list them.
    out.sort_by(|a, b| {
        a.folder
            .to_lowercase()
            .cmp(&b.folder.to_lowercase())
            .then_with(|| a.name.to_lowercase().cmp(&b.name.to_lowercase()))
    });
    out
}

fn walk_workbooks(
    root: &std::path::Path,
    dir: &std::path::Path,
    needle: &str,
    depth: usize,
    budget: &mut usize,
    out: &mut Vec<FoundFile>,
) {
    if *budget == 0 || depth > MAX_SEARCH_DEPTH || out.len() >= MAX_SEARCH_RESULTS {
        return;
    }
    *budget -= 1;
    let Ok(entries) = std::fs::read_dir(dir) else {
        // A folder this account cannot read is passed over, not reported: the
        // search is a sweep of the roots, and one refusal is not its answer.
        return;
    };
    for entry in entries.flatten() {
        if *budget == 0 || out.len() >= MAX_SEARCH_RESULTS {
            return;
        }
        let name = entry.file_name().to_string_lossy().into_owned();
        if name.starts_with('.') {
            continue;
        }
        let Ok(meta) = entry.metadata() else {
            continue;
        };
        let path = entry.path();
        if meta.is_dir() {
            walk_workbooks(root, &path, needle, depth + 1, budget, out);
            continue;
        }
        let workbook = std::path::Path::new(&name)
            .extension()
            .and_then(|ext| ext.to_str())
            .is_some_and(|ext| WORKBOOK_EXTENSIONS.contains(&ext.to_ascii_lowercase().as_str()));
        if !workbook || !name.to_lowercase().contains(needle) {
            continue;
        }
        let folder = path
            .strip_prefix(root)
            .ok()
            .and_then(|rel| rel.parent())
            .map(|rel| rel.to_string_lossy().into_owned())
            .unwrap_or_default();
        out.push(FoundFile {
            name,
            path: path.to_string_lossy().into_owned(),
            root: root.to_string_lossy().into_owned(),
            folder,
        });
    }
}

/// Reads embedded images out of a workbook, as base64, keyed by part.
///
/// Asked for in one call per sheet rather than one per picture: a design
/// document's sheet can float fifty screenshots, and every call would re-open
/// the archive and walk its directory to reach a single entry. The parts the
/// archive does not hold are left out rather than failing the call — a picture
/// that cannot be read is simply not drawn, and the cells still are.
#[tauri::command(async)]
fn read_media(path: String, parts: Vec<String>) -> Result<HashMap<String, String>, String> {
    let file = std::fs::File::open(&path).map_err(|e| e.to_string())?;
    let mut zip = zip::ZipArchive::new(BufReader::new(file)).map_err(|e| e.to_string())?;
    let mut out = HashMap::with_capacity(parts.len());
    for part in parts {
        // A lookup in the archive's own directory, so a crafted name cannot
        // escape it.
        let Ok(mut entry) = zip.by_name(&part) else {
            continue;
        };
        let mut bytes = Vec::new();
        if entry.read_to_end(&mut bytes).is_ok() {
            out.insert(part, base64(&bytes));
        }
    }
    Ok(out)
}

/// Standard base64, so the renderer can put the bytes straight into a `data:` URL.
fn base64(bytes: &[u8]) -> String {
    const ALPHABET: &[u8; 64] = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
    let mut out = String::with_capacity((bytes.len() + 2) / 3 * 4);
    for chunk in bytes.chunks(3) {
        let group = (u32::from(chunk[0]) << 16)
            | (u32::from(chunk.get(1).copied().unwrap_or(0)) << 8)
            | u32::from(chunk.get(2).copied().unwrap_or(0));
        let digit = |shift: u32| ALPHABET[(group >> shift) as usize & 63] as char;
        out.push(digit(18));
        out.push(digit(12));
        out.push(if chunk.len() > 1 { digit(6) } else { '=' });
        out.push(if chunk.len() > 2 { digit(0) } else { '=' });
    }
    out
}

/// The file a launch named on its command line: the first argument that is
/// one. Nothing else the executable is started with — a flag, an updater's own
/// file names — is a document this app opens.
fn launched_file<I, S>(args: I) -> Option<String>
where
    I: IntoIterator<Item = S>,
    S: AsRef<std::ffi::OsStr>,
{
    args.into_iter()
        .skip(1)
        .map(|arg| std::path::PathBuf::from(arg.as_ref()))
        .find(|path| path.is_file())
        .map(|path| path.to_string_lossy().into_owned())
}

/// The workbook this launch was handed, if any. Taken rather than read, so a
/// second look cannot open it twice.
#[tauri::command]
fn startup_file(state: State<'_, StartupFile>) -> Option<String> {
    state.0.lock().unwrap().take()
}

/// The workbook this window was opened to show, if it was opened that way.
/// Taken rather than read, for the same reason as the launch file above.
#[tauri::command]
fn window_file(window: tauri::WebviewWindow, state: State<'_, WindowFiles>) -> Option<String> {
    state.0.lock().unwrap().remove(window.label())
}

/// The size a window opened from a tab gets: the one the app starts with.
const WINDOW_WIDTH: f64 = 1400.0;
const WINDOW_HEIGHT: f64 = 900.0;

/// Names the windows opened from tabs. The counter is checked against the
/// windows that are up, so two of them can never share a label — which is what
/// the file each was opened with is keyed by.
static NEXT_WINDOW: AtomicU64 = AtomicU64::new(1);

/// Where the pointer let go of a tab, kept inside the monitor's usable area so
/// a window torn off near an edge still lands where it can be seen.
fn drop_point(app: &tauri::AppHandle, source: &tauri::WebviewWindow) -> Option<(f64, f64)> {
    let at = source.cursor_position().ok()?;
    let monitor = app.monitor_from_point(at.x, at.y).ok().flatten()?;
    let scale = monitor.scale_factor();
    let area = monitor.work_area();
    let left = area.position.x as f64 / scale;
    let top = area.position.y as f64 / scale;
    let right = (area.position.x + area.size.width as i32) as f64 / scale;
    let bottom = (area.position.y + area.size.height as i32) as f64 / scale;
    // The tab was under the pointer when it was let go; the new window's own
    // strip is put about where the pointer was.
    let x = (at.x / scale - 48.0).clamp(left, (right - WINDOW_WIDTH).max(left));
    let y = (at.y / scale - 14.0).clamp(top, (bottom - WINDOW_HEIGHT).max(top));
    Some((x, y))
}

/// Opens a workbook in a window of its own. The path is handed to the new
/// window through `WindowFiles`, taken when that window's front end mounts —
/// the same way a launch's own file reaches the first window.
#[tauri::command(async)]
fn open_in_new_window(
    path: String,
    app: tauri::AppHandle,
    source: tauri::WebviewWindow,
    pending: State<'_, WindowFiles>,
    store: State<'_, Shared>,
) -> Result<(), String> {
    let label = loop {
        let label = format!("file-{}", NEXT_WINDOW.fetch_add(1, Ordering::Relaxed));
        if app.get_webview_window(&label).is_none() {
            break label;
        }
    };
    pending.0.lock().unwrap().insert(label.clone(), path);

    let mut builder = tauri::WebviewWindowBuilder::new(&app, &label, tauri::WebviewUrl::App("index.html".into()))
        .title("SheetLens")
        .inner_size(WINDOW_WIDTH, WINDOW_HEIGHT)
        .min_inner_size(800.0, 500.0)
        .focused(true);
    if let Some((x, y)) = drop_point(&app, &source) {
        builder = builder.position(x, y);
    }
    let window = builder.build().map_err(|error| {
        pending.0.lock().unwrap().remove(&label);
        error.to_string()
    })?;

    // A window that is closed takes its tabs' claims with it; this is what
    // lets the books it had open go. A file it was opened with and never got
    // to take is dropped too, so a window that never mounted leaves nothing.
    let shared = store.inner().clone();
    let app = app.clone();
    let closed = window.label().to_owned();
    window.on_window_event(move |event| {
        if matches!(event, tauri::WindowEvent::Destroyed) {
            release_window(&shared, &closed);
            app.state::<WindowFiles>().0.lock().unwrap().remove(&closed);
            hide_drag_ghost_window(&app);
        }
    });
    Ok(())
}

/// Moves a tab into another window of the app, when one is under the pointer
/// the tab was let go over. A false answer means no window is there — the tab
/// stays here until the front end opens a window of its own for it.
#[tauri::command(async)]
fn move_tab_to_window(path: String, app: tauri::AppHandle, source: tauri::WebviewWindow) -> Result<bool, String> {
    let at = source.cursor_position().map_err(|error| error.to_string())?;
    let Some(target) = window_under_pointer(&app, at) else {
        return Ok(false);
    };
    // The pointer over this window is a tab let go outside its strip, not one
    // handed to a window lying behind it.
    if target.label() == source.label() {
        return Ok(false);
    }
    // To the one window, not to every window: an emit on a window is the
    // app-wide one, and the tab's old window must not open the file again.
    app.emit_to(target.label(), "move-file", path)
        .map_err(|error| error.to_string())?;
    let _ = target.set_focus();
    Ok(true)
}

/// The app window actually on top at a screen point — the one the reader is
/// looking at. A window behind another covers the point just as well, so the
/// frames alone cannot say which one a tab was let go over.
#[cfg(windows)]
fn window_under_pointer(app: &tauri::AppHandle, at: tauri::PhysicalPosition<f64>) -> Option<tauri::WebviewWindow> {
    use windows::Win32::Foundation::POINT;
    use windows::Win32::UI::WindowsAndMessaging::{GetAncestor, WindowFromPoint, GA_ROOT};

    // The point may be over the webview's own child window; the top-level
    // window it belongs to is the one the app knows.
    let top = unsafe {
        let under = WindowFromPoint(POINT {
            x: at.x.round() as i32,
            y: at.y.round() as i32,
        });
        if under.0.is_null() {
            under
        } else {
            GetAncestor(under, GA_ROOT)
        }
    };
    if top.0.is_null() {
        return None;
    }
    app.webview_windows()
        .into_values()
        .filter(|window| window.label() != GHOST_LABEL)
        .find(|window| window.hwnd().is_ok_and(|hwnd| hwnd == top))
}

/// Where there is no window-from-point to ask: the frame test, the first by
/// label when two windows cover the point.
#[cfg(not(windows))]
fn window_under_pointer(app: &tauri::AppHandle, at: tauri::PhysicalPosition<f64>) -> Option<tauri::WebviewWindow> {
    let mut found: Vec<tauri::WebviewWindow> = app
        .webview_windows()
        .into_values()
        .filter(|window| window.label() != GHOST_LABEL)
        .filter(|window| window.is_visible().unwrap_or(false) && !window.is_minimized().unwrap_or(false))
        .filter(|window| on_window(window, at))
        .collect();
    found.sort_by(|a, b| a.label().cmp(b.label()));
    found.into_iter().next()
}

/// Whether a screen point lies on a window's frame.
#[cfg(not(windows))]
fn on_window(window: &tauri::WebviewWindow, at: tauri::PhysicalPosition<f64>) -> bool {
    let (Ok(position), Ok(size)) = (window.outer_position(), window.outer_size()) else {
        return false;
    };
    on_frame(position, size, at)
}

/// The frame test itself, in physical pixels — what the pointer and a window's
/// own rect are both in.
#[cfg(any(not(windows), test))]
fn on_frame(
    position: tauri::PhysicalPosition<i32>,
    size: tauri::PhysicalSize<u32>,
    at: tauri::PhysicalPosition<f64>,
) -> bool {
    at.x >= position.x as f64
        && at.x < position.x as f64 + size.width as f64
        && at.y >= position.y as f64
        && at.y < position.y as f64 + size.height as f64
}

/// Shows the dragged tab's ghost at the pointer. The window is made the first
/// time one is needed and kept afterwards; it ignores the pointer, so it is
/// neither a drop target nor anything the drag's capture has to fight.
#[tauri::command(async)]
fn show_drag_ghost(
    name: String,
    active: bool,
    app: tauri::AppHandle,
    state: State<'_, DragGhost>,
) -> Result<(), String> {
    let content = DragGhostState { name, active };
    *state.0.lock().unwrap() = Some(content.clone());
    let window = drag_ghost_window(&app)?;
    // The page reads the state when it first comes up; this is for every drag
    // after that, when it is already listening.
    let _ = app.emit("drag-ghost", content);
    place_drag_ghost(&app, &window)?;
    window.show().map_err(|error| error.to_string())?;
    Ok(())
}

/// Moves the ghost with the pointer. Only the position is read from the OS
/// cursor, so it is right outside this window, over another one, or on another
/// monitor.
#[tauri::command(async)]
fn move_drag_ghost(app: tauri::AppHandle) {
    if let Some(window) = app.get_webview_window(GHOST_LABEL) {
        let _ = place_drag_ghost(&app, &window);
    }
}

#[tauri::command(async)]
fn hide_drag_ghost(app: tauri::AppHandle) {
    hide_drag_ghost_window(&app);
}

/// The ghost as it stands, for the page that just came up in it.
#[tauri::command]
fn drag_ghost_state(state: State<'_, DragGhost>) -> Option<DragGhostState> {
    state.0.lock().unwrap().clone()
}

fn hide_drag_ghost_window(app: &tauri::AppHandle) {
    if let Some(window) = app.get_webview_window(GHOST_LABEL) {
        let _ = window.hide();
    }
}

/// The ghost window, made the first time one is needed.
fn drag_ghost_window(app: &tauri::AppHandle) -> Result<tauri::WebviewWindow, String> {
    if let Some(window) = app.get_webview_window(GHOST_LABEL) {
        return Ok(window);
    }
    let window = tauri::WebviewWindowBuilder::new(app, GHOST_LABEL, tauri::WebviewUrl::App("ghost.html".into()))
        .title("SheetLens drag")
        .inner_size(GHOST_WIDTH, GHOST_HEIGHT)
        .decorations(false)
        .transparent(true)
        .background_color(tauri::window::Color(0, 0, 0, 0))
        .shadow(false)
        .resizable(false)
        .always_on_top(true)
        .skip_taskbar(true)
        .focused(false)
        .focusable(false)
        .visible(false)
        .build()
        .map_err(|error| error.to_string())?;
    // The pointer must find what is under the ghost — the tab's own capture
    // and the window-from-point that decides where it is let go.
    window
        .set_ignore_cursor_events(true)
        .map_err(|error| error.to_string())?;
    Ok(window)
}

/// Centres the ghost on the cursor. Physical pixels throughout: the pointer
/// and a window's position are both in them, and the monitor's scale stays out
/// of the sum.
fn place_drag_ghost(app: &tauri::AppHandle, window: &tauri::WebviewWindow) -> Result<(), String> {
    let at = app.cursor_position().map_err(|error| error.to_string())?;
    let size = window.outer_size().map_err(|error| error.to_string())?;
    let x = (at.x - size.width as f64 / 2.0).round() as i32;
    let y = (at.y - size.height as f64 / 2.0).round() as i32;
    window
        .set_position(tauri::Position::Physical(tauri::PhysicalPosition::new(x, y)))
        .map_err(|error| error.to_string())
}

#[cfg_attr(mobile, tauri::mobile_entry_point)]
pub fn run() {
    // An update that was interrupted leaves files named for exactly this; a
    // healthy install has none, and nothing else in the folder is touched.
    update::sweep_leftovers();

    tauri::Builder::default()
        // Registered ahead of everything else: a launch that finds this app
        // already running forwards its workbook to that window, rather than
        // starting an instance the WebView2 profile would refuse.
        .plugin(tauri_plugin_single_instance::init(|app, argv, _cwd| {
            let Some(path) = launched_file(argv) else {
                return;
            };
            // The window the reader is looking at takes it, and the main one
            // when none is — not every window the app has up.
            let target = app
                .webview_windows()
                .into_values()
                .find(|window| window.label() != GHOST_LABEL && window.is_focused().unwrap_or(false))
                .or_else(|| app.get_webview_window("main"));
            if let Some(window) = target {
                let _ = app.emit_to(window.label(), "open-file", path);
                let _ = window.unminimize();
                let _ = window.set_focus();
            }
        }))
        .plugin(tauri_plugin_opener::init())
        .plugin(tauri_plugin_dialog::init())
        .plugin(tauri_plugin_updater::Builder::new().build())
        .manage(Arc::new(Store::default()))
        .manage(StartupFile::default())
        .manage(WindowFiles::default())
        .manage(DragGhost::default())
        .setup(|app| {
            if let Some(path) = launched_file(std::env::args_os()) {
                *app.state::<StartupFile>().0.lock().unwrap() = Some(path);
            }
            // A window closed while another one is still up has to let go of
            // the workbooks it was holding — and of a ghost it was dragging.
            let app_handle = app.handle().clone();
            if let Some(window) = app.get_webview_window("main") {
                let shared = app.state::<Shared>().inner().clone();
                let label = window.label().to_owned();
                let handle = app_handle.clone();
                window.on_window_event(move |event| {
                    if matches!(event, tauri::WindowEvent::Destroyed) {
                        release_window(&shared, &label);
                        hide_drag_ghost_window(&handle);
                    }
                });
            }
            Ok(())
        })
        .invoke_handler(tauri::generate_handler![
            open_workbook,
            get_cells,
            search_workbook,
            sheet_layout,
            set_short_date,
            set_reader_locale,
            column_values,
            filter_rows,
            current_region,
            edge_cell,
            read_media,
            close_workbook,
            list_directory,
            search_tree,
            startup_file,
            window_file,
            open_in_new_window,
            move_tab_to_window,
            show_drag_ghost,
            move_drag_ghost,
            hide_drag_ghost,
            drag_ghost_state,
            fonts::list_fonts,
            update::update_status,
            update::update_check,
            update::update_install,
            update::update_restart
        ])
        .run(tauri::generate_context!())
        .expect("error while running tauri application");
}

#[cfg(test)]
mod tests {
    use super::*;

    /// A scratch folder for one test, named so parallel runs cannot collide.
    fn scratch(name: &str) -> std::path::PathBuf {
        let dir = std::env::temp_dir().join(format!("sheetlens-{name}-{}", std::process::id()));
        let _ = std::fs::remove_dir_all(&dir);
        std::fs::create_dir_all(&dir).unwrap();
        dir
    }

    /// A point on a window's frame is on it, one just past an edge is not —
    /// the whole of the window-under-the-pointer test. Secondary monitors can
    /// sit at negative coordinates, so the edges are taken as they come.
    #[test]
    fn a_point_on_a_windows_frame_is_told_from_one_beside_it() {
        let size = tauri::PhysicalSize::new(800, 600);
        let at = |x: f64, y: f64| tauri::PhysicalPosition::new(x, y);

        let position = tauri::PhysicalPosition::new(100, 50);
        assert!(on_frame(position, size, at(100.0, 50.0)));
        assert!(on_frame(position, size, at(899.0, 649.0)));
        assert!(!on_frame(position, size, at(99.0, 300.0)));
        assert!(!on_frame(position, size, at(900.0, 300.0)));
        assert!(!on_frame(position, size, at(300.0, 650.0)));

        let off = tauri::PhysicalPosition::new(-800, 0);
        assert!(on_frame(off, size, at(-1.0, 10.0)));
        assert!(!on_frame(off, size, at(0.0, 10.0)));
    }

    /// The path Explorer passes to "Open with" is the only argument that is a
    /// file; a flag, or a path that no longer exists, is not a document.
    #[test]
    fn a_launch_names_a_workbook_as_its_first_file_argument() {
        let dir = scratch("launched-file");
        let book = dir.join("a.xlsx");
        std::fs::write(&book, b"").unwrap();
        let exe = std::ffi::OsString::from("SheetLens.exe");
        let gone = dir.join("gone.xlsx").into_os_string();

        let args = vec![exe.clone(), "--no-window".into(), gone, book.clone().into_os_string()];
        assert_eq!(launched_file(args), Some(book.to_string_lossy().into_owned()));
        assert_eq!(launched_file(vec![exe]), None);
        std::fs::remove_dir_all(&dir).unwrap();
    }

    /// Folders first, then only the workbooks, each run by name — the order
    /// Explorer itself lists a folder in.
    #[test]
    fn lists_folders_before_workbooks_and_only_workbooks() {
        let dir = scratch("list-directory");
        std::fs::create_dir(dir.join("zeta")).unwrap();
        std::fs::create_dir(dir.join("Alpha")).unwrap();
        std::fs::write(dir.join("b.XLSX"), b"").unwrap();
        std::fs::write(dir.join("a.ods"), b"").unwrap();
        std::fs::write(dir.join("notes.txt"), b"").unwrap();
        std::fs::write(dir.join("no-extension"), b"").unwrap();

        let entries = list_directory(dir.to_string_lossy().into_owned()).unwrap();
        let listed: Vec<(String, bool)> = entries.iter().map(|e| (e.name.clone(), e.dir)).collect();
        assert_eq!(
            listed,
            vec![
                ("Alpha".to_owned(), true),
                ("zeta".to_owned(), true),
                ("a.ods".to_owned(), false),
                ("b.XLSX".to_owned(), false),
            ]
        );
        // The full path comes back, so the tree can ask for the next level.
        assert!(entries[0].path.ends_with("Alpha"));
        std::fs::remove_dir_all(&dir).unwrap();
    }

    #[test]
    fn a_folder_that_is_not_there_is_an_error() {
        let dir = std::env::temp_dir().join("sheetlens-no-such-folder-for-sure");
        let _ = std::fs::remove_dir_all(&dir);
        assert!(list_directory(dir.to_string_lossy().into_owned()).is_err());
    }

    /// A search reaches past the levels the tree has not opened, matches names
    /// without case, and leaves the bookkeeping dot-folders alone.
    #[test]
    fn search_tree_walks_the_roots_for_workbooks() {
        let dir = scratch("search-tree");
        std::fs::create_dir_all(dir.join("project").join("design")).unwrap();
        std::fs::create_dir(dir.join(".svn")).unwrap();
        std::fs::write(dir.join("project").join("design").join("Cost Report.xlsx"), b"").unwrap();
        std::fs::write(dir.join("project").join("cost summary.ods"), b"").unwrap();
        std::fs::write(dir.join("project").join("notes.txt"), b"").unwrap();
        std::fs::write(dir.join(".svn").join("cost base.xlsx"), b"").unwrap();

        let roots = vec![dir.to_string_lossy().into_owned()];
        let found = search_tree(roots.clone(), "COST".to_owned());
        let listed: Vec<(&str, &str)> = found.iter().map(|f| (f.name.as_str(), f.folder.as_str())).collect();
        assert_eq!(listed.len(), 2);
        assert_eq!(listed[0], ("cost summary.ods", "project"));
        assert_eq!(listed[1].0, "Cost Report.xlsx");
        assert!(listed[1].1.ends_with("design"), "found in {:?}", listed[1].1);
        // Each result names its root, so the tree can hang it where it lives.
        assert!(found.iter().all(|f| f.root == roots[0]));
        std::fs::remove_dir_all(&dir).unwrap();
    }

    /// Nothing typed is no walk at all.
    #[test]
    fn search_tree_with_no_query_finds_nothing() {
        let dir = scratch("search-empty");
        std::fs::write(dir.join("a.xlsx"), b"").unwrap();
        assert!(search_tree(vec![dir.to_string_lossy().into_owned()], "  ".to_owned()).is_empty());
        std::fs::remove_dir_all(&dir).unwrap();
    }
}
