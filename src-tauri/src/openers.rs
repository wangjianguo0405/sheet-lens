use super::*;
use std::path::Path;
#[cfg(windows)]
use winreg::enums::{HKEY_CLASSES_ROOT, HKEY_CURRENT_USER, HKEY_LOCAL_MACHINE};
#[cfg(windows)]
use winreg::RegKey;

/// A program the open-with submenu can hand a workbook to.
#[derive(Serialize, Clone)]
#[serde(rename_all = "camelCase")]
pub struct Opener {
    pub name: String,
    pub exe: String,
}

/// The programs this machine offers for a workbook, as name and executable.
///
/// Two sources, because either alone misses installations the other catches:
/// the spreadsheet executables Windows registered under `App Paths`, and the
/// applications claiming the file's own type through its ProgIDs — which is how
/// a program that only ever registered itself for `.xlsx` shows up. The app's
/// own executable is never one of them: handing a workbook back to this window
/// is not opening it elsewhere.
#[tauri::command(async)]
pub fn list_openers(path: String) -> Vec<Opener> {
    scan(&path)
}

/// Opens a workbook with one of the programs `list_openers` named.
///
/// A document is the first argument every one of these programs takes, so the
/// path is handed over as it is rather than through the file's default
/// association — which may well be this viewer itself.
#[tauri::command(async)]
pub fn open_with(path: String, exe: String) -> Result<(), String> {
    std::process::Command::new(&exe)
        .arg(&path)
        .spawn()
        .map(|_| ())
        .map_err(|error| error.to_string())
}

/// The spreadsheet programs this viewer is a companion to, under the
/// executable name Windows registers them by.
///
/// The shell's own friendly name is not usable for the first of these — Excel
/// writes an indirect string (`@oregres.dll,-206`) that would need a shell call
/// to resolve — and the others are no more reliable, so the names come from
/// here, with the registration and then the executable's stem behind them.
#[cfg(windows)]
const KNOWN: &[(&str, &str)] = &[
    ("excel.exe", "Microsoft Excel"),
    ("et.exe", "WPS Office"),
    ("scalc.exe", "LibreOffice Calc"),
    ("soffice.exe", "LibreOffice"),
    ("planmaker.exe", "SoftMaker PlanMaker"),
    ("gnumeric.exe", "Gnumeric"),
];

#[cfg(windows)]
fn scan(path: &str) -> Vec<Opener> {
    let mut out: Vec<Opener> = Vec::new();
    let mut seen: HashSet<String> = HashSet::new();
    let mut add = |exe: String| {
        // A registration can outlive its program; the menu may only offer what
        // is still there to start.
        if !Path::new(&exe).is_file() || is_self(&exe) {
            return;
        }
        if !seen.insert(exe.to_lowercase()) {
            return;
        }
        let name = display_name(&exe);
        out.push(Opener { name, exe });
    };

    for (exe, _) in KNOWN {
        if let Some(found) = app_path(exe) {
            add(found);
        }
    }
    if let Some(extension) = extension_of(path) {
        for progid in progids(&extension) {
            if let Some(exe) = command_of(&progid).as_deref().and_then(program_of) {
                add(exe);
            }
        }
    }
    out
}

#[cfg(not(windows))]
fn scan(_path: &str) -> Vec<Opener> {
    Vec::new()
}

/// Where an executable is installed, when the shell knows: an `App Paths`
/// entry is the program's own registration, and one may sit in either hive or,
/// for a 32-bit build, under the 64-bit view's `WOW6432Node`.
#[cfg(windows)]
fn app_path(exe: &str) -> Option<String> {
    let suffix = format!(r"SOFTWARE\Microsoft\Windows\CurrentVersion\App Paths\{exe}");
    let redirected = format!(r"SOFTWARE\WOW6432Node\Microsoft\Windows\CurrentVersion\App Paths\{exe}");
    for (hive, subkey) in [
        (HKEY_CURRENT_USER, suffix.clone()),
        (HKEY_LOCAL_MACHINE, suffix),
        (HKEY_LOCAL_MACHINE, redirected),
    ] {
        let Ok(key) = RegKey::predef(hive).open_subkey(subkey) else {
            continue;
        };
        if let Ok(value) = key.get_value::<String, _>("") {
            if !value.trim().is_empty() {
                return Some(value);
            }
        }
    }
    None
}

/// The `.xlsx` a path names, as the shell spells it.
#[cfg(windows)]
fn extension_of(path: &str) -> Option<String> {
    Path::new(path)
        .extension()
        .and_then(|ext| ext.to_str())
        .map(|ext| format!(".{}", ext.to_lowercase()))
}

/// The ProgIDs that claim an extension: the one the shell opens it with, and
/// every one offered in its "Open with" list.
#[cfg(windows)]
fn progids(extension: &str) -> Vec<String> {
    let Ok(hkcr) = RegKey::predef(HKEY_CLASSES_ROOT).open_subkey(extension) else {
        return Vec::new();
    };
    let mut found: Vec<String> = Vec::new();
    if let Ok(default) = hkcr.get_value::<String, _>("") {
        push_unique(&mut found, default);
    }
    if let Ok(list) = hkcr.open_subkey("OpenWithProgids") {
        for (name, _) in list.enum_values().flatten() {
            push_unique(&mut found, name);
        }
    }
    found
}

#[cfg(windows)]
fn push_unique(list: &mut Vec<String>, value: String) {
    let value = value.trim();
    if !value.is_empty() && !list.iter().any(|one| one.eq_ignore_ascii_case(value)) {
        list.push(value.to_owned());
    }
}

/// The command the shell runs when a ProgID is opened, as written in the
/// registry.
#[cfg(windows)]
fn command_of(progid: &str) -> Option<String> {
    RegKey::predef(HKEY_CLASSES_ROOT)
        .open_subkey(format!(r"{progid}\shell\open\command"))
        .ok()?
        .get_value::<String, _>("")
        .ok()
}

/// The executable a shell open command starts: the quoted program, or the
/// first word of one written bare. A command that starts something other than
/// an absolute path — `rundll32.exe` and the like — names no program this menu
/// can hand a file to.
pub fn program_of(command: &str) -> Option<String> {
    let command = command.trim();
    let program = match command.strip_prefix('"') {
        Some(rest) => rest.split('"').next()?,
        None => command.split_whitespace().next()?,
    };
    Path::new(program).is_absolute().then(|| program.to_owned())
}

/// The name the menu shows for an executable: the known program's, else the
/// friendly name its registration carries (when it is a plain string), else the
/// executable's own stem.
#[cfg(windows)]
fn display_name(exe: &str) -> String {
    let file = Path::new(exe).file_name().and_then(|name| name.to_str()).unwrap_or(exe);
    if let Some((_, name)) = KNOWN.iter().find(|(known, _)| known.eq_ignore_ascii_case(file)) {
        return (*name).to_owned();
    }
    if let Ok(key) = RegKey::predef(HKEY_CLASSES_ROOT).open_subkey(format!(r"Applications\{file}")) {
        if let Ok(friendly) = key.get_value::<String, _>("FriendlyAppName") {
            let friendly = friendly.trim();
            if !friendly.is_empty() && !friendly.starts_with('@') {
                return friendly.to_owned();
            }
        }
    }
    Path::new(file)
        .file_stem()
        .and_then(|stem| stem.to_str())
        .unwrap_or(file)
        .to_owned()
}

#[cfg(windows)]
fn is_self(exe: &str) -> bool {
    std::env::current_exe()
        .map(|me| me.to_string_lossy().eq_ignore_ascii_case(exe))
        .unwrap_or(false)
}
