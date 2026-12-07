//! Conditional formatting: the fill, font colour and border Excel paints over a
//! cell when a rule matches it.
//!
//! Three parts of the file have to be put together, which is why this is its own
//! module: which cells a rule covers (`<conditionalFormatting sqref>` in the
//! sheet), what it paints (`dxfId` into the workbook's `<dxfs>`), and *whether*
//! it matches — a formula, evaluated per cell with every relative reference in
//! it shifted from the top-left corner of the range it sits on. What comes out
//! is folded straight into the cell's style, so the renderer knows none of it.
//!
//! The rule types that paint through a `dxf` are read: an expression, a
//! comparison against the cell itself (`cellIs`), a text test, and duplicates.
//! Colour scales, data bars and icon sets are drawings rather than formats, and
//! a rule this cannot read paints nothing rather than something wrong.

use std::collections::{BTreeMap, BTreeSet, HashMap, HashSet};

use chrono::{Datelike, Duration, Local, NaiveDate};
use quick_xml::events::Event;
use quick_xml::Reader as XmlReader;
use quick_xml::XmlVersion;

use crate::formula::{compare, number, Formula, Value};
use crate::layout::{
    attr, color_edge, color_of, entity_text, intern, parse_cell, parse_range, set_edge, Cache, CellBorder, CellStyle,
    MergeRect, Palette, SheetLayout, Side,
};

/// The most cells any one sheet's rules may be evaluated over. A rule written
/// across whole columns asks its question of a million rows, and only the
/// sheet's own extent is ever drawn.
const MAX_CONDITIONAL_CELLS: usize = 200_000;

mod apply;
mod model;
mod parse;

#[cfg(test)]
mod tests;

pub use apply::*;
pub use model::*;
pub use parse::*;
