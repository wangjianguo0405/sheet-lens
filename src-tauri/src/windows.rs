use super::*;

/// The file a launch named on its command line: the first argument that is
/// one. Nothing else the executable is started with — a flag, an updater's own
/// file names — is a document this app opens.
pub fn launched_file<I, S>(args: I) -> Option<String>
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
pub fn startup_file(state: State<'_, StartupFile>) -> Option<String> {
    state.0.lock().unwrap().take()
}

/// The workbook this window was opened to show, if it was opened that way.
/// Taken rather than read, for the same reason as the launch file above.
#[tauri::command]
pub fn window_file(window: tauri::WebviewWindow, state: State<'_, WindowFiles>) -> Option<String> {
    state.0.lock().unwrap().remove(window.label())
}

/// The size a window opened from a tab gets: the one the app starts with.
pub const WINDOW_WIDTH: f64 = 1400.0;
pub const WINDOW_HEIGHT: f64 = 900.0;

/// Names the windows opened from tabs. The counter is checked against the
/// windows that are up, so two of them can never share a label — which is what
/// the file each was opened with is keyed by.
pub static NEXT_WINDOW: AtomicU64 = AtomicU64::new(1);

/// Where the pointer let go of a tab, kept inside the monitor's usable area so
/// a window torn off near an edge still lands where it can be seen.
pub fn drop_point(app: &tauri::AppHandle, source: &tauri::WebviewWindow) -> Option<(f64, f64)> {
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
pub fn open_in_new_window(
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
            destroy_drag_ghost(&app);
        }
    });
    Ok(())
}

/// Moves a tab into another window of the app, when one is under the pointer
/// the tab was let go over. A false answer means no window is there — the tab
/// stays here until the front end opens a window of its own for it.
#[tauri::command(async)]
pub fn move_tab_to_window(path: String, app: tauri::AppHandle, source: tauri::WebviewWindow) -> Result<bool, String> {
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
pub fn window_under_pointer(app: &tauri::AppHandle, at: tauri::PhysicalPosition<f64>) -> Option<tauri::WebviewWindow> {
    use ::windows::Win32::Foundation::POINT;
    use ::windows::Win32::UI::WindowsAndMessaging::{GetAncestor, WindowFromPoint, GA_ROOT};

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
pub fn window_under_pointer(app: &tauri::AppHandle, at: tauri::PhysicalPosition<f64>) -> Option<tauri::WebviewWindow> {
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
pub fn on_window(window: &tauri::WebviewWindow, at: tauri::PhysicalPosition<f64>) -> bool {
    let (Ok(position), Ok(size)) = (window.outer_position(), window.outer_size()) else {
        return false;
    };
    on_frame(position, size, at)
}

/// The frame test itself, in physical pixels — what the pointer and a window's
/// own rect are both in.
#[cfg(any(not(windows), test))]
pub fn on_frame(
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
pub fn show_drag_ghost(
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
pub fn move_drag_ghost(app: tauri::AppHandle) {
    if let Some(window) = app.get_webview_window(GHOST_LABEL) {
        let _ = place_drag_ghost(&app, &window);
    }
}

#[tauri::command(async)]
pub fn hide_drag_ghost(app: tauri::AppHandle) {
    hide_drag_ghost_window(&app);
}

/// The ghost as it stands, for the page that just came up in it.
#[tauri::command]
pub fn drag_ghost_state(state: State<'_, DragGhost>) -> Option<DragGhostState> {
    state.0.lock().unwrap().clone()
}

pub fn hide_drag_ghost_window(app: &tauri::AppHandle) {
    if let Some(window) = app.get_webview_window(GHOST_LABEL) {
        let _ = window.hide();
    }
}

/// Destroys a ghost left behind by a closing window. Hidden is not gone: an
/// open window — visible or not — keeps the app from being "last one closed",
/// and the ghost would outlive every window the reader can see. The next drag
/// builds a fresh one.
pub fn destroy_drag_ghost(app: &tauri::AppHandle) {
    if let Some(window) = app.get_webview_window(GHOST_LABEL) {
        let _ = window.destroy();
    }
}

/// The ghost window, made the first time one is needed.
pub fn drag_ghost_window(app: &tauri::AppHandle) -> Result<tauri::WebviewWindow, String> {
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
pub fn place_drag_ghost(app: &tauri::AppHandle, window: &tauri::WebviewWindow) -> Result<(), String> {
    let at = app.cursor_position().map_err(|error| error.to_string())?;
    let size = window.outer_size().map_err(|error| error.to_string())?;
    let x = (at.x - size.width as f64 / 2.0).round() as i32;
    let y = (at.y - size.height as f64 / 2.0).round() as i32;
    window
        .set_position(tauri::Position::Physical(tauri::PhysicalPosition::new(x, y)))
        .map_err(|error| error.to_string())
}
