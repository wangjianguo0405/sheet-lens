//! Column widths, row heights, merges, autofilter and per-cell styling.
//!
//! calamine parses cell values only — its `Metadata` carries sheet names and
//! types, and `Range::width()` counts cells rather than pixels. All of this
//! lives in the workbook's XML, so we unzip it and read it directly.

use std::collections::{HashMap, HashSet};
use std::fs::File;
use std::io::{BufRead, BufReader, Read, Seek};
use std::sync::OnceLock;

use quick_xml::Reader as XmlReader;
use quick_xml::XmlVersion;
use quick_xml::events::{BytesRef, BytesStart, Event};
use serde::Serialize;
use zip::read::ZipArchive;

use crate::drawing;

/// Excel's stock column width when a sheet declares nothing.
const STOCK_COL_WIDTH_CHARS: f64 = 8.43;
const STOCK_ROW_HEIGHT_PT: f64 = 15.0;
/// Excel's "automatic" colour, and what most plain borders really mean.
pub(crate) const BLACK: &str = "#000000";
const WHITE: &str = "#FFFFFF";

/// The legacy indexed palette (ECMA-376 §18.8.27) that `indexed="N"` refers to.
/// Most workbooks leave it alone; the 23 in the corpus that override it write
/// `<colors><indexedColors>` at the end of styles.xml.
const INDEXED: [&str; 64] = [
    "000000", "FFFFFF", "FF0000", "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF", "000000", "FFFFFF", "FF0000",
    "00FF00", "0000FF", "FFFF00", "FF00FF", "00FFFF", "800000", "008000", "000080", "808000", "800080", "008080",
    "C0C0C0", "808080", "9999FF", "993366", "FFFFCC", "CCFFFF", "660066", "FF8080", "0066CC", "CCCCFF", "000080",
    "FF00FF", "FFFF00", "00FFFF", "800080", "800000", "008080", "0000FF", "00CCFF", "CCFFFF", "CCFFCC", "FFFF99",
    "99CCFF", "FF99CC", "CC99FF", "FFCC99", "3366FF", "33CCCC", "99CC00", "FFCC00", "FF9900", "FF6600", "666699",
    "969696", "003366", "339966", "003300", "333300", "993300", "993366", "333399", "333333",
];

/// The two colour tables a `<color>` can name: the theme's twelve slots and the
/// workbook's indexed palette. Both travel together wherever a colour is read.
#[derive(Clone, Copy)]
pub(crate) struct Palette<'a> {
    pub theme: &'a [Option<String>],
    pub indexed: &'a [Option<String>],
}

impl Palette<'_> {
    /// For callers that resolve no colours, and for tests.
    #[cfg(test)]
    pub(crate) const EMPTY: Palette<'static> = Palette {
        theme: &[],
        indexed: &[],
    };
}

/// The workbook's indexed palette, merged over the stock table.
///
/// Excel writes `<indexedColors>` after the fonts, fills and borders that refer
/// to it, so the walk cannot discover it in time; it is read once before the
/// walk instead. A file with 64 entries redefines every index, one with 56
/// starts at 8 (the first eight are fixed).
fn indexed_palette(xml: &str) -> Vec<Option<String>> {
    let mut palette: Vec<Option<String>> = INDEXED.iter().map(|hex| Some(format!("#{hex}"))).collect();
    let Some(start) = xml.find("<indexedColors") else {
        return palette;
    };
    let Some(open_end) = xml[start..].find('>').map(|at| start + at + 1) else {
        return palette;
    };
    let Some(end) = xml[open_end..].find("</indexedColors>").map(|at| open_end + at) else {
        return palette;
    };
    let mut colors = Vec::new();
    let mut rest = &xml[open_end..end];
    while let Some(at) = rest.find("rgb=\"") {
        rest = &rest[at + 5..];
        let Some(close) = rest.find('"') else { break };
        if let Some(color) = parse_color(&rest[..close]) {
            colors.push(color);
        }
        rest = &rest[close + 1..];
    }
    let offset = if colors.len() >= 64 { 0 } else { 8 };
    for (index, color) in colors.into_iter().enumerate() {
        if let Some(slot) = palette.get_mut(offset + index) {
            *slot = Some(color);
        }
    }
    palette
}

/// The theme's twelve colours, in the order `theme="N"` indexes them.
///
/// That order is *not* the order `theme1.xml` lists them in — the file puts
/// dk1 first while the index starts at lt1.
fn theme_slots(scheme: &HashMap<String, String>) -> Vec<Option<String>> {
    const ORDER: [&str; 12] = [
        "lt1", "dk1", "lt2", "dk2", "accent1", "accent2", "accent3", "accent4", "accent5", "accent6", "hlink",
        "folHlink",
    ];
    ORDER.iter().map(|name| scheme.get(*name).cloned()).collect()
}
/// Excel's stock font. Cells inherit this size, so the grid renders text at the
/// same scale as the workbook rather than picking its own.
const STOCK_FONT_PT: f64 = 11.0;

/// Widest range we are willing to expand into per-column entries.
const MAX_EXPANDED_COLUMNS: u32 = 4096;
/// Guards against a pathological file turning into unbounded memory.
const MAX_MERGES: usize = 20_000;
/// Excel's own sheet limits, so a bogus dimension cannot blow up the grid.
const MAX_SHEET_ROWS: u32 = 1_048_576;
const MAX_SHEET_COLS: u32 = 16_384;

/// Column widths in pixels, for the one place that cannot wait for a proper
/// answer.
///
/// A column's stored width is in units of the *workbook font's* maximum digit
/// width, and that metric is in no part of the file — Excel itself reads it off
/// the installed font. The grid measures it in the renderer and does this
/// conversion there; the drawing pass needs pixels before the renderer exists,
/// so it borrows Calibri's 7. Shapes never carry that geometry — the renderer
/// places every anchor against its own measured widths — so the approximation
/// only decides how far the sheet's scrollable extent stretches over a drawing.
fn chars_to_px(chars: f64) -> f64 {
    (chars * 7.0 + 5.0).round()
}

/// Row heights are in points; CSS pixels are 96/72 of a point.
fn points_to_px(points: f64) -> f64 {
    (points * 4.0 / 3.0).round()
}

/// Font sizes keep their fraction: 11pt is 14.67px, and rounding to 15 would
/// visibly change how much text a column fits.
fn points_to_font_px(points: f64) -> f64 {
    (points * 4.0 / 3.0 * 100.0).round() / 100.0
}

mod drawing_link;
mod model;
mod notes;
mod sheet;
mod strings;
mod style;
mod workbook;

#[cfg(test)]
mod tests;

pub use drawing_link::*;
pub use model::*;
pub use notes::*;
pub use sheet::*;
pub use strings::*;
pub use style::*;
pub use workbook::*;

/// Workbook-wide parse results. The styles and theme tables are shared by every
/// sheet, and re-reading them per switch cost tens — once over 100 — milliseconds.
#[derive(Default)]
pub struct Cache {
    loaded: bool,
    theme: Vec<Option<String>>,
    /// The theme's own line widths, which a shape's `lnRef idx` selects from.
    ln_widths: Vec<f64>,
    /// The theme's `fillStyleLst`, which a shape's `fillRef idx` selects from.
    fill_styles: Vec<ThemeFill>,
    /// The faces the theme's font scheme names, which a shape's
    /// `a:latin typeface="+mn-ea"` and its like point at.
    theme_fonts: HashMap<String, String>,
    styles: Styles,
    /// Shared strings split into coloured runs, one slot per `<si>` in the
    /// order the sheet's cells index them. Nearly every string in every sheet is
    /// shared, so this is read once per workbook rather than once per sheet.
    rich_strings: Vec<Option<Vec<RichRun>>>,
    /// The same table in the order the sheet's cells index it. Only a formula
    /// being evaluated needs to look a string up by number — everything drawn
    /// carries its text already.
    shared_strings: Vec<String>,
}

impl Cache {
    /// What an `dxfId` in a conditional-format rule points at.
    pub(crate) fn patches(&self) -> &[crate::cond::Patch] {
        &self.styles.dxfs
    }

    pub(crate) fn shared_strings(&self) -> &[String] {
        &self.shared_strings
    }

    /// The two colour tables together, for anything resolving a `<color>`.
    pub(crate) fn palette(&self) -> Palette<'_> {
        Palette {
            theme: &self.theme,
            indexed: &self.styles.indexed,
        }
    }

    pub fn load(&mut self, path: &str) -> Result<(), String> {
        if self.loaded {
            return Ok(());
        }
        let file = File::open(path).map_err(|e| e.to_string())?;
        let mut zip = ZipArchive::new(BufReader::new(file)).map_err(|e| e.to_string())?;
        self.theme = theme_slots(&read_theme(&mut zip));
        self.ln_widths = read_line_widths(&mut zip);
        self.fill_styles = read_theme_fills(&mut zip);
        self.theme_fonts = read_theme_fonts(&mut zip);
        self.styles = read_styles(&mut zip, &self.theme);
        // Absent in a workbook that writes its strings inline, which is why
        // this is a lookup on failure rather than an error.
        if let Ok(xml) = read_entry(&mut zip, "xl/sharedStrings.xml") {
            let palette = Palette {
                theme: &self.theme,
                indexed: &self.styles.indexed,
            };
            self.rich_strings = rich_strings(&xml, palette);
            self.shared_strings = shared_strings(&xml);
        }
        self.loaded = true;
        Ok(())
    }
}

/// How much of a sheet's part is read when looking for its tab colour.
/// `<sheetPr>` is the first thing after the root element, and a sheet's XML
/// runs to megabytes.
const SHEET_HEAD_BYTES: u64 = 8192;

/// The sheets the workbook keeps out of sight: `<sheet state="hidden">`.
///
/// Excel hides the tab, and its own Unhide list is the only way back, so a
/// viewer that drew these would show a workbook that does not look like the one
/// Excel opens. `state="veryHidden"` is hidden the same way here — Excel keeps
/// those out of its Unhide list because a macro is usually what put them there,
/// and nothing in the corpus uses the value.
/// How a sheet was left when the file was saved: which view it was in, whether
/// its tab was the selected one, and where its cursor sits.
///
/// Excel keeps these in the sheet's own `<sheetViews>`, and they decide what a
/// reader should open on — a workbook saved on sheet 3 in Page Break Preview
/// with `D5:E7` selected is not opened on sheet 1 at A1, as it used to be.
/// Read up front with the tab colours, before any layout.
#[derive(Serialize, Clone, Default, Debug, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct SheetState {
    /// `<sheetView tabSelected="1">`: the tab the file was saved on.
    pub selected: bool,
    /// `<sheetView view>` — `pageBreakPreview` is the only one this viewer
    /// draws differently; `normal` and `pageLayout` are both the ordinary
    /// grid here.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub view: Option<String>,
    /// `<selection activeCell sqref>`: where the cursor was.
    #[serde(skip_serializing_if = "Option::is_none")]
    pub selection: Option<SavedSelection>,
}

/// A saved cursor: the active cell, and every area the selection covered.
#[derive(Serialize, Clone, Default, Debug, PartialEq)]
#[serde(rename_all = "camelCase")]
pub struct SavedSelection {
    /// Zero-based `[row, col]`.
    pub active: [u32; 2],
    /// `sqref` split into rectangles. Rows and columns selected whole
    /// (`3:3`) have no cell reference to parse and are left out; the active
    /// cell still lands where the file put it.
    pub areas: Vec<MergeRect>,
}

/// Reads one sheet's layout, reusing the workbook-wide tables in `cache`.
pub fn read_cached(cache: &mut Cache, path: &str, sheet: &str) -> Result<SheetLayout, String> {
    cache.load(path)?;
    let file = File::open(path).map_err(|e| e.to_string())?;
    let mut zip = ZipArchive::new(BufReader::new(file)).map_err(|e| e.to_string())?;
    let workbook = read_entry(&mut zip, "xl/workbook.xml")?;
    let rels = read_entry(&mut zip, "xl/_rels/workbook.xml.rels")?;
    let part = sheet_part(&workbook, &rels, sheet)?;
    // The sheet is read whole rather than streamed straight out of the archive,
    // because a conditional format asks a question that spans the sheet — what
    // does the cell three columns over hold — and only the walk itself can stay
    // local to one row.
    let sheet_xml = read_entry(&mut zip, &part)?;
    let mut layout = parse_sheet(sheet_xml.as_bytes(), &cache.styles, &cache.rich_strings)?;
    // A string may be written inline instead of into the shared table, and
    // those cells keep their runs on the cell itself — a workbook is free to
    // mix the two forms, and one of them is read here rather than in the table.
    layout.rich_cells.extend(inline_rich_cells(&sheet_xml, cache.palette()));
    // A sheet with no `_xlnm.Print_Area` still gets shaded by Excel, which falls
    // back to the range it would print. Leaving this `None` painted those sheets
    // white to the edge while every other sheet in the same workbook greyed out
    // past its last cell.
    layout.print_area = print_area(&workbook, sheet).or_else(|| layout.print_region());
    layout.page_setup.print_titles = print_titles(&workbook, sheet);
    layout.names = visible_names(&workbook, sheet);
    layout.page_setup.print_dpi = read_print_dpi(&mut zip, &part);
    read_drawings(&mut zip, cache, &part, &mut layout);
    read_notes(&mut zip, &part, &mut layout);
    layout.hyperlinks = read_hyperlinks(&mut zip, &part, &sheet_xml);
    // Last, so that the extent a rule is clamped to is the finished one.
    crate::cond::apply(&sheet_xml, cache, &mut layout);
    Ok(layout)
}

/// The part a worksheet relates to by relationship type — its comments, which
/// no element in the sheet names directly.
fn part_by_type<R: Read + Seek>(zip: &mut ZipArchive<R>, part: &str, suffix: &str) -> Option<String> {
    let (dir, base) = part.rsplit_once('/')?;
    let rels = read_entry(zip, &format!("{dir}/_rels/{base}.rels")).ok()?;
    scan(&rels, b"Relationship").into_iter().find_map(|element| {
        let kind = element.get("type")?;
        if !kind.ends_with(suffix) {
            return None;
        }
        Some(resolve_target(dir, element.get("target")?))
    })
}

/// The DPI the sheet was last laid out for: the DEVMODE in the workbook's
/// printer settings part. Excel writes one of these per sheet when a sheet is
/// printed, and the 600 dpi it carries is what the page breaks are snapped to.
fn read_print_dpi<R: Read + Seek>(zip: &mut ZipArchive<R>, part: &str) -> Option<u16> {
    let bin = part_by_type(zip, part, "/printerSettings")?;
    let mut entry = zip.by_name(&bin).ok()?;
    let mut bytes = Vec::new();
    entry.read_to_end(&mut bytes).ok()?;
    devmode_dpi(&bytes)
}

/// `dmPrintQuality` (offset 90) is a positive DPI, or a `DMRES_*` code when
/// negative — in which case `dmYResolution` (offset 96) is the real number.
fn devmode_dpi(bytes: &[u8]) -> Option<u16> {
    let word = |at: usize| bytes.get(at..at + 2).map(|b| i16::from_le_bytes([b[0], b[1]]));
    let quality = word(90)?;
    let dpi = if quality > 0 { quality } else { word(96)? };
    (72..=4800).contains(&dpi).then_some(dpi as u16)
}
