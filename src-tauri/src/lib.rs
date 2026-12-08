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

mod commands;
mod openers;
mod state;
mod windows;

#[cfg(test)]
mod tests;

pub use commands::*;
pub use openers::*;
pub use state::*;
pub use windows::*;
