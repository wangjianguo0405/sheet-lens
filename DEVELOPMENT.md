# Development

**English** | [简体中文](docs/DEVELOPMENT.zh-CN.md)

SheetLens is built on Tauri 2, Rust (with [calamine](https://github.com/tafia/calamine) for cell values) and React 19 + Tailwind. The grid is a renderer of its own rather than an off-the-shelf spreadsheet library: it reads the workbook XML directly to reproduce the layout — column widths, row heights, merges, borders, fills, fonts, print areas, and the shapes and pictures floating above the cells — and paints what Excel renders onto a canvas.

## Building from source

```bash
pnpm install
pnpm tauri dev                   # development, with hot reload
pnpm tauri build --no-bundle     # portable exe written to src-tauri/target/release
```

Cargo names artifacts after the crate version, so each released version leaves its own copy of the dev build in `src-tauri/target/debug`. `pnpm clean` clears `src-tauri/target`; releases are built in CI.

## Tests

```bash
cd src-tauri && cargo test
```

The suite runs `samples/sample-design.xlsx`, which is the feature checklist: every capability the app implements has a sample here — fonts (including accounting underlines), the built-in number and date format tables, theme and indexed palettes, alignment and rotation, all border styles, solid and pattern fills, rich text, frozen and split views, gridlines and headings turned off, hidden rows/columns/sheets, outline groups, every conditional-format type and icon set, data validation, merged-header filters, custom filters, borders at hidden row/column boundaries, fills and borders across merges, overflow and repeated rich text, shapes (including all 54 shape presets, cropping and adjustments), pictures, comments, print areas and page setup, x14 data bars and their axes, a custom indexed palette, a formula sheet covering the formula engine's functions and cross-sheet references, plus a 12,000-row sheet for paging.

Seven further ignored tests read a workbook from your own machine (`SHEETLENS_XLSX`) — the only way to verify parsing against real documents: profile switching, row styles in a long sheet, rich text, drawings, conditional formatting, and the two dumps (the browser fixture and cell borders).

```bash
SHEETLENS_XLSX="/path/to/book.xlsx" SHEETLENS_SHEET="Sheet1" \
  cargo test --release profile_switch -- --ignored --nocapture
```

## How Excel fidelity is checked

Against Excel itself, on real documents:

- `Shape.CopyPicture` puts Excel's own rendering on the clipboard — a bitmap, or an SVG with real path commands when a shape is selected. It is the fastest way to see what a callout or brace *should* look like.
- `ExportAsFixedFormat` writes the print area to a vector PDF.
- The ignored dump tests print each sheet's shapes, anchors and colours, or a shape's resolved width and position, so differences can be read as numbers rather than guessed at.
- In a development build, `Ctrl+Shift+D` puts the same resolved numbers on screen: the sheet's font and measured digit width, the default column width and row height, the resolved style and borders of the selected cell, and every shape's box.

This is hard largely because Excel's layout units are its own. Column width is a multiple of the widest digit in the workbook font — 8px for Yu Gothic, 7px for Calibri — and nothing in the file says which; row height is in points; the cell padding is derived from the same digit width.

The measurement fixtures live in `dev-harness/`, exist only on this machine and are gitignored; see `AGENTS.md` for how to use them.

## Where to look next

- [`docs/architecture.md`](docs/architecture.md) — a directory-by-directory, file-by-file map of the code
- [`AGENTS.md`](AGENTS.md) — project conventions
- [`RELEASING.md`](RELEASING.md) — release steps
