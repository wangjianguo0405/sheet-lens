use super::*;

#[derive(Serialize, Clone)]
pub struct Cell {
    /// "empty" | "text" | "number" | "bool" | "date" | "error"
    pub kind: &'static str,
    pub text: String,
}

#[derive(Serialize, Clone)]
#[serde(rename_all = "camelCase")]
pub struct SheetInfo {
    pub name: String,
    pub rows: u32,
    pub cols: u32,
    /// The sheet tab's own colour (`<tabColor>`), as `#RRGGBB`. Excel shows it
    /// as a strip under the tab, and a tab with none has none.
    pub tab_color: Option<String>,
    /// Whether the file hides the sheet (`<sheet state="hidden">`). Excel draws
    /// no tab for one of these and reaches it only through Unhide.
    pub hidden: bool,
    /// Whether the sheet defines a `_xlnm.Print_Area` of its own. A workbook
    /// with none anywhere opens in the ordinary view rather than under the page
    /// shading, so this is read before any layout is.
    pub print_area: bool,
    /// How the file left this sheet: the view it was in, whether its tab was
    /// the selected one, and where its cursor was. Absent for a sheet whose
    /// part could not be read.
    #[serde(flatten)]
    pub state: layout::SheetState,
}

#[derive(Serialize, Clone)]
#[serde(rename_all = "camelCase")]
pub struct WorkbookInfo {
    pub path: String,
    pub file_name: String,
    pub sheets: Vec<SheetInfo>,
    /// The theme's ten base colours, in the order the palette grid shows them.
    /// Empty when the file carries no theme.
    pub theme_colors: Vec<String>,
}

#[derive(Serialize)]
pub struct Hit {
    pub sheet: String,
    pub row: u32,
    pub col: u32,
    pub text: String,
}

#[derive(Serialize)]
pub struct ValueCount {
    pub value: String,
    pub count: u32,
}

/// A rectangle on the sheet, in zero-based cells.
#[derive(Serialize, Clone, Debug, PartialEq)]
pub struct Block {
    pub row: u32,
    pub col: u32,
    pub rows: u32,
    pub cols: u32,
}

/// One cell on the sheet, in zero-based coordinates.
#[derive(Serialize, Clone, Debug, PartialEq)]
pub struct CellPos {
    pub row: u32,
    pub col: u32,
}

pub struct Sheet {
    pub range: Range<Data>,
    /// Top-left cell of the stored range, in absolute sheet coordinates.
    pub origin: (u32, u32),
}

pub struct Book {
    pub info: WorkbookInfo,
    pub sheets: HashMap<String, Sheet>,
    /// Parsed lazily — layout needs a second pass over the zip, and most opens
    /// only ever look at one sheet.
    pub layouts: HashMap<String, SheetLayout>,
    /// Theme and style tables, shared by every sheet in the workbook.
    pub layout_cache: layout::Cache,
    /// The file asks Excel to work every formula out again when it opens it,
    /// so the values cached beside the formulas are not what Excel shows.
    pub recalculate: bool,
}
