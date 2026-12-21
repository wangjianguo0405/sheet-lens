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

/// The start page's search reaches below the folder it starts in — matching
/// folders at any depth and the workbooks in them — rather than filtering the
/// one level the table lists. Folders come first, then the workbooks by name.
#[test]
fn search_directory_walks_below_the_folder_for_folders_and_workbooks() {
    let dir = scratch("search-directory");
    std::fs::create_dir_all(dir.join("Costs").join("Deep")).unwrap();
    std::fs::create_dir(dir.join(".svn")).unwrap();
    std::fs::write(dir.join("Cost Summary.xlsx"), b"").unwrap();
    std::fs::write(dir.join("Costs").join("Cost Detail.xlsx"), b"").unwrap();
    std::fs::write(dir.join("Costs").join("Deep").join("cost final.ods"), b"").unwrap();
    std::fs::write(dir.join("Costs").join("Deep").join("notes.txt"), b"").unwrap();
    std::fs::write(dir.join(".svn").join("cost base.xlsx"), b"").unwrap();

    let found = search_directory(dir.to_string_lossy().into_owned(), "COST".to_owned());
    let listed: Vec<(&str, bool)> = found.iter().map(|e| (e.name.as_str(), e.dir)).collect();
    assert_eq!(
        listed,
        vec![
            ("Costs", true),
            ("Cost Detail.xlsx", false),
            ("cost final.ods", false),
            ("Cost Summary.xlsx", false),
        ]
    );
    // Each hit names the file it is, and one from the deepest folder carries
    // the whole path it is opened by.
    assert!(found.iter().all(|e| e.path.ends_with(&e.name)));
    assert!(
        found
            .iter()
            .any(|e| e.name == "cost final.ods" && e.path.contains("Deep"))
    );
    std::fs::remove_dir_all(&dir).unwrap();
}

/// Nothing typed is no walk at all.
#[test]
fn search_directory_with_no_query_finds_nothing() {
    let dir = scratch("search-directory-empty");
    std::fs::write(dir.join("a.xlsx"), b"").unwrap();
    assert!(search_directory(dir.to_string_lossy().into_owned(), "  ".to_owned()).is_empty());
    std::fs::remove_dir_all(&dir).unwrap();
}

/// A shell open command names its program quoted, or bare before its
/// arguments; a command that starts something other than an absolute program
/// is not one this menu can hand a workbook to.
#[cfg(windows)]
#[test]
fn a_shell_open_command_names_its_program() {
    assert_eq!(
        program_of(r#""C:\Program Files\Microsoft Office\Root\Office16\EXCEL.EXE" "%1""#).as_deref(),
        Some(r"C:\Program Files\Microsoft Office\Root\Office16\EXCEL.EXE")
    );
    assert_eq!(
        program_of(r#"C:\Tools\et.exe "%1""#).as_deref(),
        Some(r"C:\Tools\et.exe")
    );
    assert_eq!(program_of("rundll32.exe shell32.dll,OpenAs_RunDLL %1"), None);
    assert_eq!(program_of(""), None);
}

/// A picture is typed by its bytes, not its name: one workbook stores a PNG
/// under `xl/media/image2.tmp`, and the renderer needs the real type for its
/// `data:` URL. WMF and EMF cannot be drawn in the webview and answer none
/// rather than being sent on to fail there.
#[test]
fn an_images_type_comes_from_its_first_bytes() {
    assert_eq!(image_mime(b"\x89PNG\r\n\x1a\nrest"), Some("image/png"));
    assert_eq!(image_mime(b"\xff\xd8\xff\xe0rest"), Some("image/jpeg"));
    assert_eq!(image_mime(b"GIF89a rest"), Some("image/gif"));
    assert_eq!(image_mime(b"GIF87a rest"), Some("image/gif"));
    assert_eq!(image_mime(b"BM rest"), Some("image/bmp"));
    assert_eq!(image_mime(b"RIFF\x00\x00\x00\x00WEBPVP8 rest"), Some("image/webp"));
    assert_eq!(image_mime(b"II\x2a\x00rest"), Some("image/tiff"));
    assert_eq!(image_mime(b"MM\x00\x2arest"), Some("image/tiff"));
    assert_eq!(image_mime(b"<svg xmlns=\"x\"></svg>"), Some("image/svg+xml"));
    assert_eq!(
        image_mime(b"\xef\xbb\xbf \n<?xml version=\"1.0\"?><svg/>"),
        Some("image/svg+xml")
    );
}

/// Everything else is left out: clip art the browser cannot draw, markup that
/// is not a drawing, and bytes that are no image at all.
#[test]
fn an_undrawable_part_answers_no_type() {
    let mut emf = [0u8; 44];
    emf[0] = 1;
    emf[40..44].copy_from_slice(b" EMF");
    assert_eq!(image_mime(&emf), None);
    assert_eq!(image_mime(b"\xd7\xcd\xc6\x9a rest"), None);
    assert_eq!(image_mime(b"<html></html>"), None);
    assert_eq!(image_mime(b""), None);
    assert_eq!(image_mime(b"not an image"), None);
}

/// Embedded images reach the renderer as `data:` URLs, so the encoder has to be
/// standard base64: padded to a multiple of four, with the six-bit tail in the
/// low bits and `+` and `/` where the URL-safe alphabet would not do.
#[test]
fn base64_pads_every_tail_to_a_multiple_of_four() {
    assert_eq!(base64(b""), "");
    assert_eq!(base64(b"f"), "Zg==");
    assert_eq!(base64(b"fo"), "Zm8=");
    assert_eq!(base64(b"foo"), "Zm9v");
    assert_eq!(base64(b"foob"), "Zm9vYg==");
    assert_eq!(base64(b"foobar"), "Zm9vYmFy");
    assert_eq!(base64(&[0x00, 0xff, 0x10]), "AP8Q");
    assert_eq!(base64(&[0xfb, 0xff]), "+/8=");
}

/// The start page asks about every file it lists in one call; a file that has
/// moved or been deleted answers nulls for its own row rather than taking the
/// rest of the list down with it.
#[test]
fn file_info_reports_a_missing_file_as_nulls_beside_the_ones_that_are_there() {
    let dir = scratch("file-info");
    let book = dir.join("a.xlsx");
    std::fs::write(&book, b"hello").unwrap();
    let missing = dir.join("gone.xlsx");

    let asked = vec![
        book.to_string_lossy().into_owned(),
        missing.to_string_lossy().into_owned(),
    ];
    let answered = file_info(asked.clone());
    assert_eq!(answered.len(), 2);
    assert_eq!(answered[0].path, asked[0]);
    assert_eq!(answered[0].size, Some(5));
    assert!(answered[0].modified.is_some());
    assert_eq!(answered[1].path, asked[1]);
    assert_eq!(answered[1].size, None);
    assert_eq!(answered[1].modified, None);
    std::fs::remove_dir_all(&dir).unwrap();
}

/// A window that goes away takes its claim on every workbook with it, and a
/// workbook goes only when the last window holding it has let go — another
/// window that still has a tab on the same file keeps it open.
#[test]
fn a_closed_window_lets_go_of_its_workbooks_and_only_those() {
    let empty_book = |path: &str| Book {
        info: WorkbookInfo {
            path: path.to_owned(),
            file_name: path.to_owned(),
            sheets: Vec::new(),
            theme_colors: Vec::new(),
        },
        sheets: HashMap::new(),
        layouts: HashMap::new(),
        layout_cache: layout::Cache::default(),
        recalculate: false,
    };
    let store = Arc::new(Store::default());
    {
        let mut books = store.0.lock().unwrap();
        books.insert(
            "shared.xlsx".to_owned(),
            Held {
                book: empty_book("shared.xlsx"),
                owners: HashSet::from(["main".to_owned(), "file-1".to_owned()]),
            },
        );
        books.insert(
            "own.xlsx".to_owned(),
            Held {
                book: empty_book("own.xlsx"),
                owners: HashSet::from(["file-1".to_owned()]),
            },
        );
    }

    release_window(&store, "file-1");
    {
        let books = store.0.lock().unwrap();
        assert!(!books.contains_key("own.xlsx"));
        let held = books.get("shared.xlsx").expect("shared workbook still open");
        assert_eq!(held.owners, HashSet::from(["main".to_owned()]));
    }

    release_window(&store, "main");
    assert!(store.0.lock().unwrap().is_empty());
}
