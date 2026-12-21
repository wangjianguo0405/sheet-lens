use super::*;

/// Parses every sheet's layout ahead of time.
///
/// A 2.5 MB sheet is roughly 100 ms of XML to walk, a visible stall every time
/// the user switches to it. Doing the work up front costs nothing the user is
/// waiting on.
pub fn warm_layouts(store: Shared, path: String, names: Vec<String>) {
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
pub fn open_workbook(
    path: String,
    window: tauri::WebviewWindow,
    store: State<'_, Shared>,
) -> Result<WorkbookInfo, String> {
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
pub fn get_cells(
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
pub fn search_workbook(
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
pub fn sheet_layout(path: String, sheet: String, store: State<'_, Shared>) -> Result<SheetLayout, String> {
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
pub fn set_short_date(pattern: String) {
    layout::set_short_date(pattern);
}

/// The reader's language, for the built-in date ids 27–36 and 50–58 that carry
/// no code in the file — each language's Excel reads them its own way. Sent
/// once at startup, before any workbook is opened, like the short date.
#[tauri::command]
pub fn set_reader_locale(tag: String) {
    apply_reader_locale(&tag);
}

pub fn apply_reader_locale(tag: &str) {
    let locale = layout::reader_locale_from_tag(tag);
    layout::set_reader_locale(locale);
    numfmt::set_reader_locale(locale);
}

#[tauri::command(async)]
#[allow(clippy::too_many_arguments)] // the front end invokes it by argument name
pub fn column_values(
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
    let scope = excel::FilterScope {
        sheet: &sheet,
        first_row,
        last_row,
        criteria: &criteria,
    };
    held.book.column_values(&scope, col, query.as_deref(), MAX_VALUES)
}

#[tauri::command(async)]
pub fn filter_rows(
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
    let scope = excel::FilterScope {
        sheet: &sheet,
        first_row,
        last_row,
        criteria: &criteria,
    };
    held.book.filter_rows(&scope, MAX_FILTER_ROWS)
}

#[tauri::command(async)]
pub fn current_region(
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
pub fn edge_cell(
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
pub fn close_workbook(path: String, window: tauri::WebviewWindow, store: State<'_, Shared>) {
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
pub fn release_window(store: &Shared, label: &str) {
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
pub struct DirEntry {
    pub name: String,
    pub path: String,
    pub dir: bool,
}

/// The extensions the reader can open. Mirrors `EXCEL_EXTENSIONS` on the
/// frontend: the tree lists folders beside these and nothing else, so a folder
/// full of `.svn` bookkeeping or lock files reads as what it is to this app.
pub const WORKBOOK_EXTENSIONS: [&str; 5] = ["xlsx", "xlsm", "xls", "xlsb", "ods"];

#[tauri::command(async)]
pub fn list_directory(path: String) -> Result<Vec<DirEntry>, String> {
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

/// A workbook's size and modification time, for the start page's table.
#[derive(serde::Serialize)]
#[serde(rename_all = "camelCase")]
pub struct FileInfo {
    pub path: String,
    pub size: Option<u64>,
    /// Milliseconds since the Unix epoch, which the window formats itself.
    pub modified: Option<u64>,
}

/// Reads the metadata of the files the start page lists. A file that has moved
/// or been deleted comes back with nulls rather than failing the whole list,
/// so one stale entry cannot empty every other row's columns.
#[tauri::command(async)]
pub fn file_info(paths: Vec<String>) -> Vec<FileInfo> {
    paths
        .into_iter()
        .map(|path| {
            let meta = std::fs::metadata(&path);
            FileInfo {
                size: meta
                    .as_ref()
                    .ok()
                    .filter(|meta| meta.is_file())
                    .map(std::fs::Metadata::len),
                modified: meta
                    .ok()
                    .and_then(|meta| meta.modified().ok())
                    .and_then(|time| time.duration_since(std::time::UNIX_EPOCH).ok())
                    .map(|age| age.as_millis() as u64),
                path,
            }
        })
        .collect()
}

/// How much of a root one file-name search walks before it stops: enough to
/// cover a checkout, near enough nothing that a root pointed at by mistake
/// cannot hold the reader waiting.
pub const MAX_SEARCH_DIRS: usize = 5_000;
pub const MAX_SEARCH_RESULTS: usize = 200;
pub const MAX_SEARCH_DEPTH: usize = 12;

/// One workbook a folder search found.
#[derive(serde::Serialize)]
#[serde(rename_all = "camelCase")]
pub struct FoundFile {
    pub name: String,
    pub path: String,
    /// The root the search reached it under.
    pub root: String,
    /// The folder it sits in, relative to that root.
    pub folder: String,
}

/// Finds workbooks by name under the given roots.
///
/// The tree lists a folder only once it is opened, so it cannot help find a
/// workbook three levels down. This walks instead, past the dot-folders a
/// working copy keeps its bookkeeping in, and gives up at a fixed number of
/// folders and results rather than walking however large the root turns out
/// to be.
#[tauri::command(async)]
pub fn search_tree(roots: Vec<String>, query: String) -> Vec<FoundFile> {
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

pub fn walk_workbooks(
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

/// Finds folders and workbooks by name anywhere below one folder, for the
/// start page's search box. The table itself lists a level at a time, so a
/// filter of that list would never reach a workbook in a subfolder; this walks
/// instead, with the same budgets and the same dot-folders left alone as the
/// tree's search.
#[tauri::command(async)]
pub fn search_directory(path: String, query: String) -> Vec<DirEntry> {
    let needle = query.trim().to_lowercase();
    let mut out = Vec::new();
    if needle.is_empty() {
        return out;
    }
    let mut budget = MAX_SEARCH_DIRS;
    walk_entries(std::path::Path::new(&path), &needle, 0, &mut budget, &mut out);
    // Folders first, then the workbooks, each run by name as the table lists
    // them; the path settles two rows of the same name in different folders.
    out.sort_by(|a, b| {
        b.dir
            .cmp(&a.dir)
            .then_with(|| a.name.to_lowercase().cmp(&b.name.to_lowercase()))
            .then_with(|| a.path.to_lowercase().cmp(&b.path.to_lowercase()))
    });
    out
}

fn walk_entries(dir: &std::path::Path, needle: &str, depth: usize, budget: &mut usize, out: &mut Vec<DirEntry>) {
    if *budget == 0 || depth > MAX_SEARCH_DEPTH || out.len() >= MAX_SEARCH_RESULTS {
        return;
    }
    *budget -= 1;
    let Ok(entries) = std::fs::read_dir(dir) else {
        // A folder this account cannot read is passed over, as in the tree's
        // search: one refusal is not the whole answer.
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
            if name.to_lowercase().contains(needle) {
                out.push(DirEntry {
                    name,
                    path: path.to_string_lossy().into_owned(),
                    dir: true,
                });
            }
            walk_entries(&path, needle, depth + 1, budget, out);
            continue;
        }
        let workbook = std::path::Path::new(&name)
            .extension()
            .and_then(|ext| ext.to_str())
            .is_some_and(|ext| WORKBOOK_EXTENSIONS.contains(&ext.to_ascii_lowercase().as_str()));
        if !workbook || !name.to_lowercase().contains(needle) {
            continue;
        }
        out.push(DirEntry {
            name,
            path: path.to_string_lossy().into_owned(),
            dir: false,
        });
    }
}

/// One embedded image, as the renderer needs it: the type its bytes are, and
/// the bytes themselves.
#[derive(Serialize)]
pub struct MediaPart {
    pub mime: &'static str,
    pub data: String,
}

/// Reads embedded images out of a workbook, keyed by part.
///
/// Asked for in one call per sheet rather than one per picture: a design
/// document's sheet can float fifty screenshots, and every call would re-open
/// the archive and walk its directory to reach a single entry. The parts the
/// archive does not hold are left out rather than failing the call — a picture
/// that cannot be read is simply not drawn, and the cells still are.
#[tauri::command(async)]
pub fn read_media(path: String, parts: Vec<String>) -> Result<HashMap<String, MediaPart>, String> {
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
        if entry.read_to_end(&mut bytes).is_ok()
            && let Some(mime) = image_mime(&bytes)
        {
            out.insert(
                part,
                MediaPart {
                    mime,
                    data: base64(&bytes),
                },
            );
        }
    }
    Ok(out)
}

/// What an image part really holds, read from its first bytes rather than from
/// its name: a workbook may keep a picture under any extension — one file
/// stores a PNG as `xl/media/image2.tmp` — and the type is what a `data:` URL
/// needs. WMF and EMF, which older documents use for clip art, cannot be drawn
/// by the browser and answer none rather than being sent on to fail there.
pub(crate) fn image_mime(bytes: &[u8]) -> Option<&'static str> {
    const PNG: &[u8] = &[0x89, b'P', b'N', b'G', 0x0D, 0x0A, 0x1A, 0x0A];
    if bytes.starts_with(PNG) {
        return Some("image/png");
    }
    if bytes.starts_with(&[0xFF, 0xD8, 0xFF]) {
        return Some("image/jpeg");
    }
    if bytes.starts_with(b"GIF87a") || bytes.starts_with(b"GIF89a") {
        return Some("image/gif");
    }
    if bytes.starts_with(b"BM") {
        return Some("image/bmp");
    }
    if bytes.len() >= 12 && bytes.starts_with(b"RIFF") && &bytes[8..12] == b"WEBP" {
        return Some("image/webp");
    }
    if bytes.starts_with(&[0x49, 0x49, 0x2A, 0x00]) || bytes.starts_with(&[0x4D, 0x4D, 0x00, 0x2A]) {
        return Some("image/tiff");
    }
    if is_svg(bytes) {
        return Some("image/svg+xml");
    }
    None
}

/// An SVG starts as text, not with a signature: after any BOM and leading
/// whitespace, either the root element itself or an XML declaration opening a
/// document whose `<svg>` element follows.
fn is_svg(bytes: &[u8]) -> bool {
    let head = &bytes[..bytes.len().min(2048)];
    let text = head.strip_prefix(&[0xEF, 0xBB, 0xBF]).unwrap_or(head);
    let Some(at) = text.iter().position(|byte| !byte.is_ascii_whitespace()) else {
        return false;
    };
    let text = &text[at..];
    text.starts_with(b"<svg") || (text.starts_with(b"<?xml") && text.windows(4).any(|window| window == b"<svg"))
}

/// Standard base64, so the renderer can put the bytes straight into a `data:` URL.
pub fn base64(bytes: &[u8]) -> String {
    const ALPHABET: &[u8; 64] = b"ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/";
    let mut out = String::with_capacity(bytes.len().div_ceil(3) * 4);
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
        .manage(update::UpdateState::default())
        .setup(|app| {
            if let Some(path) = launched_file(std::env::args_os()) {
                *app.state::<StartupFile>().0.lock().unwrap() = Some(path);
            }
            // A window closed while another one is still up has to let go of
            // the workbooks it was holding — and of a ghost it was dragging.
            // The ghost is destroyed rather than hidden: a hidden window still
            // counts as open, and it would keep the process alive after the
            // last real window has gone.
            let app_handle = app.handle().clone();
            if let Some(window) = app.get_webview_window("main") {
                let shared = app.state::<Shared>().inner().clone();
                let label = window.label().to_owned();
                let handle = app_handle.clone();
                window.on_window_event(move |event| {
                    if matches!(event, tauri::WindowEvent::Destroyed) {
                        release_window(&shared, &label);
                        destroy_drag_ghost(&handle);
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
            file_info,
            search_tree,
            search_directory,
            startup_file,
            window_file,
            open_in_new_window,
            list_openers,
            open_with,
            move_tab_to_window,
            show_drag_ghost,
            move_drag_ghost,
            hide_drag_ghost,
            drag_ghost_state,
            fonts::list_fonts,
            update::update_status,
            update::update_check,
            update::update_download,
            update::update_download_state,
            update::update_downloaded,
            update::update_discard,
            update::update_install,
            update::update_cancel,
            update::update_restart
        ])
        .run(tauri::generate_context!())
        .expect("error while running tauri application");
}
