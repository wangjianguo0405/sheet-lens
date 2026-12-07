# SheetLens

**English** | [简体中文](docs/README.zh-CN.md) | [日本語](docs/README.ja.md)

A fast, local-first Excel viewer. Open a workbook and see what Excel shows —
without waiting for Excel.

`xlsx`, `xlsm`, `xls`, `xlsb` and `ods` all open; the older formats have no zip to
read, so they fall back to plain defaults.

## What it does

- Several workbooks open at once, each a tab that drags to reorder and closes on
  a middle click or from its own menu; a tab moves into a window of its own, the
  file tree opens a workbook straight into one, a File menu reopens one from the
  list of those opened lately, and a start page pins the workbooks and folders
  you keep coming back to
- A folder tree of your own, beside the grid or on the start page: open folders
  a level at a time, find a workbook by name across every root, open one with a
  click
- The workbook's sheet list: hidden and pinned sheets, tab colours, hide and
  unhide, and a sheet tab strip with a "…" at either end
- Workbook search, go-to, column filters and a formula bar
- Cell, row/column and rectangular-block selection, by dragging or with Shift
  and the arrows; Ctrl+A takes the region around the cursor, then the whole sheet
- Ctrl+C in Excel's own text format: tabs between columns, newlines between rows,
  hidden rows and columns left out; Alt+; narrows the selection itself to the
  visible cells
- The clipboard also carries the cells as HTML, so a paste into Excel keeps
  fonts, fills, borders and merged ranges
- A ribbon for formatting — font, size, bold, italic, underline, alignment,
  fill and font colour, freeze and split — for the session only, never written
  back to the file
- Freeze panes and Excel's split view, and each sheet opens where the file left it
- Conditional formatting, notes, validation lists and outline groups drawn as
  Excel draws them
- Ctrl+wheel zoom, on Excel's zoom steps, with its bottom-right control
- Shapes and pictures above the cells: callouts, connectors, braces, gradients —
  drawn from ECMA-376's preset geometry table rather than reverse-engineered
- The print area as page-break preview shows it: shading outside it, and the
  heavy blue rule on its boundary
- Merged regions, text spilling into empty neighbours, indentation, and borders
  resolved the way Excel resolves a shared edge
- English, Chinese and Japanese — the system's language at first, switchable in
  the app
- A portable Windows build that updates itself from signed releases

## Downloading and running

The [latest release](https://github.com/wangjianguo0405/sheet-lens/releases/latest)
ships a portable Windows build: unzip `SheetLens_<version>_x64-portable.zip`
anywhere and run `SheetLens.exe`. Nothing is installed. The build updates itself
from signed releases — it checks at startup, and again when you open the update
dialog. Windows 10 or later with WebView2.

## Not implemented

Bookmarks and comparing two workbooks. Threaded comments and legacy VML form
controls are not read — the older notes Excel keeps in VML are. A preset the
table does not name, or one whose path uses a command the renderer does not
handle, falls back to a rectangle. WMF and EMF pictures cannot be drawn at all.
