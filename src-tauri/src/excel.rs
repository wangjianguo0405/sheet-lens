use std::cell::RefCell;
use std::collections::{HashMap, HashSet};
use std::fmt::Write as _;
use std::path::Path;

use calamine::{open_workbook_auto, Data, ExcelDateTime, Range, Reader};
use regex::{Regex, RegexBuilder};
use serde::Serialize;

use crate::formula::{Formula, Value};
use crate::layout::{self, SheetLayout};
use crate::numfmt;

const MAX_HITS: usize = 5000;
const HIT_PREVIEW_CHARS: usize = 200;

mod filter;
mod model;
mod read;

#[cfg(test)]
mod tests;

pub use filter::*;
pub use model::*;
pub use read::*;
