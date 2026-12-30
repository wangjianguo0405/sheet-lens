use super::*;

/// How far a drawing reaches in the sheet's own grid. Only the layout's extent
/// uses it — how many columns and rows the scroller has to hold — so its
/// approximate column widths never touch what is drawn: the renderer places
/// every anchor itself, against the widths it measured.
pub struct Grid {
    /// Cumulative left edge of columns `0..=cols`, in pixels.
    pub col_starts: Vec<f64>,
    pub default_col_width: f64,
    pub row_heights: HashMap<u32, f64>,
    pub default_row_height: f64,
    pub rows: u32,
}

impl Grid {
    pub fn new(
        cols: u32,
        col_widths: &HashMap<u32, f64>,
        default_col_width: f64,
        rows: u32,
        row_heights: &HashMap<u32, f64>,
        default_row_height: f64,
    ) -> Self {
        // A file can size a column or row the used range never reaches, and the
        // renderer draws that size once a drawing stretches the sheet's extent to
        // it. The walk-back has to lay the grid out the same way, or its far
        // corner lands on a default-sized cell while the renderer puts the real
        // one there — a 1920px picture anchored at B on a sheet used only through
        // H came out a third wider than its own `ext` (2026-12-10).
        let cols = cols.max(col_widths.keys().max().map_or(0, |col| col + 1));
        let rows = rows.max(row_heights.keys().max().map_or(0, |row| row + 1));
        let mut col_starts = Vec::with_capacity(cols as usize + 2);
        let mut x = 0.0;
        for col in 0..=cols {
            col_starts.push(x);
            x += col_widths.get(&col).copied().unwrap_or(default_col_width);
        }
        col_starts.push(x);
        Self {
            col_starts,
            default_col_width: default_col_width.max(1.0),
            row_heights: row_heights.clone(),
            default_row_height: default_row_height.max(1.0),
            rows,
        }
    }

    /// A shape can sit past the sheet's own extent — Excel keeps one anchored to
    /// a cell the used range never grew to — so both lookups extrapolate with the
    /// default size rather than clamping to the edge.
    pub fn col_start(&self, col: u32) -> f64 {
        match self.col_starts.get(col as usize) {
            Some(start) => *start,
            None => {
                let end = self.col_starts.last().copied().unwrap_or(0.0);
                let past = f64::from(col - (self.col_starts.len() as u32 - 1));
                end + self.default_col_width * past
            }
        }
    }

    pub fn row_height(&self, row: u32) -> f64 {
        self.row_heights.get(&row).copied().unwrap_or(self.default_row_height)
    }

    pub fn row_start(&self, row: u32) -> f64 {
        // Only ever asked about a row a shape is anchored near, and rows past the
        // declared heights are uniform, so the walk is short in practice.
        (0..row).map(|index| self.row_height(index)).sum()
    }

    /// The column and row an anchor's bottom-right corner falls in. Sized
    /// anchors are measured in pixels and walked back through this grid's
    /// widths; a two-cell anchor names its own far corner.
    pub fn reach(&self, anchor: &Anchor) -> (u32, u32) {
        match anchor {
            Anchor::TwoCell { to_col, to_row, .. } => (*to_col, *to_row),
            Anchor::OneCell {
                col,
                x,
                row,
                y,
                width,
                height,
            } => {
                let (to_col, _) = self.col_at(self.col_start(*col) + x + width);
                let (to_row, _) = self.row_at(self.row_start(*row) + y + height);
                (to_col, to_row)
            }
            Anchor::Absolute { x, y, width, height } => {
                let (to_col, _) = self.col_at(x + width);
                let (to_row, _) = self.row_at(y + height);
                (to_col, to_row)
            }
        }
    }

    /// The column a pixel offset falls in, plus the pixels into it.
    pub fn col_at(&self, x: f64) -> (u32, f64) {
        let last = self.col_starts.len().saturating_sub(2);
        let index = match self.col_starts[..=last]
            .binary_search_by(|start| start.partial_cmp(&x).unwrap_or(std::cmp::Ordering::Less))
        {
            Ok(index) => index.min(last),
            Err(0) => 0,
            Err(index) => (index - 1).min(last),
        };
        let mut col = index as u32;
        let mut start = self.col_starts[index];
        // Only past the table does every column take the default width. Inside
        // it the search already landed on the column, which may be wider than
        // the default — stepping over it put a picture anchored in a wide
        // column many columns to its right.
        while index == last && x >= start + self.default_col_width {
            start += self.default_col_width;
            col += 1;
        }
        (col, x - start)
    }

    /// The row a pixel offset falls in, plus the pixels into it. Rows are walked
    /// rather than precomputed: a sheet can claim a million of them, and only a
    /// handful of shapes are placed this way.
    pub fn row_at(&self, y: f64) -> (u32, f64) {
        let mut start = 0.0;
        let mut row = 0;
        while row < self.rows && y >= start + self.row_height(row) {
            start += self.row_height(row);
            row += 1;
        }
        // Past the sheet's own rows the walk continues with the default
        // height. A walk that stopped inside one must not: a declared row can
        // be far taller than the default, and stepping over it put a picture
        // anchored in a tall row many rows too low.
        while row >= self.rows && y >= start + self.default_row_height {
            start += self.default_row_height;
            row += 1;
        }
        (row, (y - start).max(0.0))
    }
}
