# Changelog

**English** | [简体中文](docs/CHANGELOG.zh-CN.md) | [日本語](docs/CHANGELOG.ja.md)

One section per release. The section for the version being published becomes
both the release notes on GitHub and the notes the app shows when it offers the
update — so write it for whoever is being asked to install it, not for whoever
wrote the code.

Within a section the entries are grouped: **Added** for what a sheet could not
do before, **Improved** for what it now does differently, and **Fixed** for what
it used to get wrong. A release with nothing to say under one of them leaves
that group out.

## [1.0.60] - 2026-12-30

### Fixed

- Pictures are no longer stretched on sheets with wide columns: images anchored to a single cell or placed at an absolute position — including pictures inside a group — are now drawn at the size recorded in the file, so their place and proportions match Excel.

## [1.0.59] - 2026-12-25

### Fixed

- Flipping a shape horizontally or vertically no longer mirrors its text: glyphs stay upright and lines or columns keep their order and alignment, as in Excel.

## [1.0.58] - 2026-12-25

### Added

- Clicking a cell with a hyperlink now follows it: a link to another cell or sheet takes you there and scrolls it into view, and a web address opens in your browser.

### Fixed

- Text boxes with vertical text now render the way Excel does — characters stacked upright, turned sideways or reading bottom to top, with the columns in the right order — and shape text follows Excel's line spacing, including paragraph line spacing such as 150%.
- Shapes that take their look from the workbook theme now match Excel: gradient fills, the darker and lighter parts of preset shapes (such as a smiley's eyes or a cube's sides), and colours with tint/shade adjustments.
- Connectors that run exactly along a row or column no longer disappear.
- Shapes built around a full circle, such as a sun's core, no longer lose the circle.

## [1.0.57] - 2026-12-21

### Fixed

- Clicking a folder in the start page's file tree search results now opens that folder in the list beside it, instead of only folding or unfolding the result tree.

## [1.0.56] - 2026-12-18

### Added

- Multiple files can be selected on the start page with Ctrl/Shift-clicks, Ctrl+A, or by dragging a box with the left mouse button, and opened together with double-click, Enter, or Open.

### Improved

- Settings → Update management now has separate switches for automatically checking for updates and automatically downloading them, plus a check interval (1, 4, 12 or 24 hours; default 4 hours).
- The start page's file tree is always shown; its View menu entry is gone.
- The start page keeps its state while a workbook is open: on returning, the sort, filter tab, search text, selected rows, scroll position and loaded folder/file information are as they were left instead of reloading.
- The row of open workbook tabs along the top no longer loses height to a horizontal scrollbar; rolling the mouse wheel over the tabs or sliding a trackpad sideways scrolls them left and right.
- Dragging a column or row boundary to an edge of the sheet scrolls the sheet in that direction, and dragging past zero keeps hiding lines as it scrolls; releasing at the edge no longer selects a row or column.

### Fixed

- Opening a cell's edit field with double-click or F2 now puts the keyboard focus in it right away, so Escape closes it without clicking into it first, and closing the field returns the keys to the grid.
- Clicking the first search result when it lies on another sheet now scrolls that sheet to the hit immediately.

## [1.0.55] - 2026-12-17

### Fixed

- Zooming the sheet no longer thickens borders or gridlines: cell borders, gridlines, the selection outline and the copy marquee keep their screen width at every zoom, and dashed borders keep their dash pattern too.
- Dragging across the formula bar's value no longer highlights the cell reference in the name box.
- Selecting text in a cell's edit box by dragging no longer makes the field scroll or jump the selection to the end when the pointer leaves the cell; the selection stays within the visible text and follows the pointer back inside.
- Refreshing a folder from the start page's file tree now refreshes the table as well when it is showing that folder or one below it.
- Row heights can be dragged down to a single pixel before hiding, the way column widths already could, instead of stopping at a minimum and vanishing.

## [1.0.54] - 2026-12-17

### Added

- SheetLens can update itself in the background: with the single Auto-update switch on, it checks at startup and periodically, downloads a verified new release into a local cache, and keeps it across restarts. Installing still asks first. Update management in Settings is now the one update screen, showing checking, download progress, Cancel, Download update and Restart and update; a waiting or downloaded release is marked on the start page sidebar and opens Update management directly, and release entries mark NEW and the running version Current. The separate update dialog is gone.

## [1.0.53] - 2026-12-16

### Improved

- Dragging a column or row border now shows a guide line across the sheet and its width or height, and columns can be narrowed down to a single pixel before hiding, as in Excel. Double-clicking a column border to fit no longer stops at a fixed minimum width, and an empty column returns to the sheet's default width.
- Reload now reads the workbook from disk afresh and resets the session's changes — column widths and row heights, hidden lines, moved shapes, filters, marks, colours, freeze, split, scroll and zoom — back to what the file says.

### Fixed

- Hiding columns or rows no longer leaves their filter buttons, validation prompts or an open cell field behind; they disappear with the row or column.
- Shapes anchored to hidden rows or columns now shrink or disappear the way Excel's do, instead of leaving a small strip on screen.

## [1.0.52] - 2026-12-16

### Added

- Dragging a column's border on the column header past the column's left edge hides it, and dragging on hides the columns before it one after another — dragging AA's edge left to O hides O through AA. Dragging back brings them out again. A selected run of columns widens, narrows and hides together, and rows work the same way on the row header. Dragging the border of hidden columns or rows outward pulls the hidden one back out to the width dragged.

## [1.0.51] - 2026-12-14

### Added

- The start page's table sorts by its column heads: a click on Name, Location, Modified or Size sorts on it, a second turns it round, and the name is the order the page opens in. The arrow sits in the middle of its column, and the handles that widen a column stay in sight.
- Increase Font Size and Decrease Font Size on the Home tab now work on the selection, stepping through Excel's own sizes — 8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72.
- Ctrl+Shift+E shows or hides the file tree beside an open workbook; the View menu and the shortcut list name it too.

### Fixed

- The start page's search looked only at the folder on screen. It now walks every folder below it, so a workbook in a subfolder is found too; a folder that cannot be read is passed over.

## [1.0.50] - 2026-12-10

### Added

- Zoom to Selection on the View tab fits the selection to the window: a block by both of its sides, whole rows by their height and whole columns by their width, and a merged cell by the whole merged region.
- The start page opens a workbook or a folder on a double click, as Explorer does; a single click only selects the row. Back and Forward buttons walk the folders visited, and the mouse's own side buttons do the same.
- The start page's file list draws as details, a compact list or icons: Ctrl+wheel over it steps a size at a time — details and the list at three sizes each, then small, medium and large icons — and the button beside the count picks a view outright. The choice is remembered.
- The start page's sidebar folds to an icon rail: Recent and Favorites switch the list without unfolding it, and the file tree opens beside its icon the way a submenu does.

### Improved

- The ribbon follows Excel more closely. Sheet Options is two stacks of View and Print boxes for gridlines and headings, and the right-to-left row is gone as current Excel no longer offers it; Scale to Fit shows the file's own scale and page counts; the View tab's zoom button names itself as Excel's, with the current percentage in its tooltip; the Outline group gains Excel's carets and the Show/Hide Detail rows; the clipboard's Paste and Copy take Excel's carets and Paste follows the length of its word; the Editing group is three small rows beside two large menus, and Borders wears its dashed-cell glyph.
- The View tab's Gridlines and Headings switches now work, reading the sheet's own settings, and the same switches on Page Layout stay in step. Filtering takes Excel's funnel, the page-break button a divider icon of its own, and Page Break Preview its own icon too.

### Fixed

- Zoom to Selection measured a merged cell as a single cell, which pinned the zoom at 400% on a merged region; it now fits the whole merge.

## [1.0.49] - 2026-12-10

### Improved

- The ribbon is rebuilt after Excel's own: command tabs across the top — Home, Insert, Draw, Page Layout, Formulas, Data, Review, View — with icon-and-label buttons grouped under their names. Commands the viewer cannot run yet keep their place, greyed, ready to light up as they land, and the strip folds itself down as the window narrows instead of hiding commands. It does not animate.
- The start page's search is kept when a workbook is opened from it and closed again.

### Fixed

- A picture anchored to a single cell was stretched when the sheet's used range was narrower than the picture; it now draws at exactly the size the file gives it, as Excel does

## [1.0.48] - 2026-12-10

### Improved

- The start page's search, tabs and column heads stay put while the file rows scroll under them; browsing into a folder from the table leaves a breadcrumb trail back — click any crumb, or step up with the arrow

### Fixed

- Closing the last window could leave SheetLens running with no window anywhere; the hidden window kept for dragging tabs outlived the real ones, and the app now quits when its windows are gone

## [1.0.47] - 2026-12-10

### Added

- A per-user installer, so installing and updating no longer needs administrator rights

### Improved

- The start page is rebuilt around a table: recent files, favourites and the folder tree on the left; name, location, modified date and size on the right. Columns drag and keep their widths, the table searches and narrows to spreadsheets, and picking a folder — in the tree or in a row — lists its contents there, with the folder highlighted in the tree
- The keyboard shortcuts moved into a searchable dialog, opened from Help in the menu button; type a key or an action, like Ctrl+B, to find its row
- The start page's folder tree has a switch of its own, separate from the workbook's tree
- The top toolbar is folded into one menu button at the head of the tab strip (File, View, Help), so the tab strip is the window's first row and the sheet gets the room back; the tabs now look like a browser's — a pinned Home tab first, the active tab a white card with rounded feet, the workbook's own mark, and a close button always in reach
- Undo and redo moved into an Edit group at the head of the ribbon
- The start page remembers the folder picked in its tree, so opening a workbook and coming back stays there, and the open dialog starts in that folder — or in the folder of the workbook opened last
- Settings moved to the foot of the start page's sidebar: the language, the automatic update check, the version and the project's address; a new Updates page lists what changed in each version and checks by hand
- A waiting release marks the settings entry with a dot

## [1.0.46] - 2026-12-09

### Fixed

- Pictures were missing from sheets whose workbook stores the image under a file name without a picture extension, such as `.tmp`; the image's type is now read from its own bytes, so these are drawn too

## [1.0.45] - 2026-12-08

### Added

- "Open with" now lists the spreadsheet applications installed on this machine — Microsoft Excel, WPS Office, LibreOffice and their like — and opens the workbook with the one chosen; the system default stays as the last item

### Fixed

- Pictures anchored to a single cell were drawn stretched, and several columns and rows away from where the file puts them, on sheets whose columns or rows are larger than the default

## [1.0.44] - 2026-12-08

### Fixed

- Reloading a workbook with Ctrl+R shrank the rows whose height SheetLens had fitted to their wrapped text; a file that stores no row heights is now fitted again on every reload

## [1.0.43] - 2026-12-07

### Added

- Each window's title — the name Windows shows on its taskbar button and preview — now names the workbook it is showing, like `Book1.xlsx - SheetLens`; the start page keeps just the app's name

### Improved

- The portable folder keeps the translated readmes and changelogs in a `docs/` folder next to the executable, leaving only the English copies beside `SheetLens.exe`; updates refresh them where they are

### Fixed

- Holding Shift while scrolling over a picture or shape scrolled the sheet vertically instead of horizontally; the wheel now turns the same way whether the pointer is over a cell or over a drawing

## [1.0.42] - 2026-12-03

### Fixed

- Applying a filter while the sheet was scrolled near the bottom of a long table blanked the whole window; the view now keeps its row, as Excel does

## [1.0.41] - 2026-12-03

### Added

- Cells whose date format is one of Excel's locale-dependent built-in ones now show dates the way the reader's language writes them — Chinese, Japanese and Korean in their own order and AM/PM markers, Japanese with era names
- Date formats accept the `aaa` and `aaaa` weekday names, in the reader's language

### Improved

- The colour menus show the open workbook's theme grid — ten colours with five tints under each, as Excel draws it — rather than one fixed 2013 palette that was a row short and a step off in places

### Fixed

- Some files showed dates as their serial numbers, because their built-in date formats are numbered per locale and were not recognised
- A hidden column's text was painted into the visible column beside it

## [1.0.40] - 2026-12-03

### Added

- The file tree's context menu can open a workbook in a window of its own
- Go To and the name box take Excel's references: whole rows (`282`, `5:6`), whole columns (`D`, `B:D`), blocks (`A1:C5`) and comma-separated areas (`A1:B2,D1`)
- Alt+; selects the visible cells only — the hidden rows and columns come off the selection, and the name box shows the separate blocks it leaves
- Ctrl+C also writes HTML, so a paste into Excel keeps fonts, fills, borders and merged ranges, down to the colour and weight of part of a cell's text

### Improved

- Copying leaves hidden rows and columns out — filtered-out rows too — the way Excel's clipboard text does

### Fixed

- A long value keeps overflowing its cell after the cell scrolls off to the left, until the text's own start scrolls out
- A merged cell's focus cross kept its full span once the cell scrolled out of view
- Rows carrying a merged cell no longer take part in the automatic row height, as with Excel's AutoFit

## [1.0.39] - 2026-12-02

### Added

- A file tab can be moved to a window of its own from its context menu, rather than opening the file twice
- Dragging a file tab out of the strip gives it a window of its own; dropping it on another SheetLens window moves it there. The dragged tab follows the pointer as a small tab-shaped ghost — outside the window too — a window left with no tabs closes, and the cursor is a hand while dragging

## [1.0.38] - 2026-12-02

### Improved

- Zoom behaves like Excel's: the status bar's − and + buttons move 10% a click, Ctrl+wheel 15% a notch, and the slider is continuous between 10% and 400% instead of snapping to a few fixed stops

### Fixed

- A shape's text now sits where Excel draws it: an ellipse lays its text out in the inscribed rectangle, and a shape's lines use the font's own spacing instead of a fixed 1.2, so the ● marks and callout text no longer drift out of place

## [1.0.37] - 2026-11-28

### Added

- A cell whose file carries only a formula — a workbook saved to recalculate on open has no cached values — now shows its result: cell and range references, other sheets, and the functions the documents use, including SUM, COUNTIF/COUNTIFS, IF, VLOOKUP, OFFSET, INDIRECT, TEXT, DATE and the text functions
- Number formats are drawn, not only dates: thousands separators, percentages, accounting formats that keep the currency symbol left and the number right, custom suffixes, scientific notation, fractions and elapsed times

### Fixed

- A formula that builds an address with `&` lost the character while its text was read, leaving the cell blank
- Workbooks that recalculate on open used to show the values they had cached; their formulas are worked out now, the rest of a shared formula's cells included
- COUNTIF and COUNTIFS counted blanks differently from Excel; their criteria follow Excel's rules now
- MIN and MAX compared from zero, so a range of positive numbers could report a minimum of 0

## [1.0.36] - 2026-11-27

### Added

- A workbook's row in the file tree has a Refresh of its own, so a file that appeared beside the one being read can be brought in without folding the folder to reach its menu; the filtered view refreshes by running the search again

### Fixed

- Holding a sheet tab against either end of the strip keeps it scrolling, so a sheet can be dragged past the tabs that are on screen
- Arrow keys did nothing on a filtered sheet: the cursor stepped onto a row the filter hides, where it cannot be seen. It now lands on the next row or column that is shown

## [1.0.35] - 2026-11-26

### Fixed

- Clicking a file tab anywhere but on its name — the padding around it, the rule under it — did nothing; the whole tab switches now
- A workbook set in ＭＳ Ｐゴシック came out with a page break too many: Excel fits about a tenth more rows on each page than the file's own row heights add up to, and SheetLens now lays the pages out that way too
- Reloading a workbook left its floating pictures as they were while the rest of it followed the file; they are read again with it
- A release published while the app stayed open went unnoticed until the next restart, since the check only ran at startup; it now runs again every four hours

## [1.0.34] - 2026-11-26

### Fixed

- A cell border whose file names no colour was drawn almost as faint as a gridline, so a bordered table read as if it had no borders; it is now drawn in Excel's automatic ink, black

## [1.0.33] - 2026-11-25

### Added

- Choosing SheetLens from Windows' "Open with" now opens the file: with the app closed it starts on that workbook, and with a window already up the workbook opens as another tab in it

### Fixed

- Tab and Enter on a merged cell moved nowhere; they now step to the cell past the merge, as the arrow keys already did, reversing with Shift

## [1.0.32] - 2026-11-24

### Added

- A workbook's row in the file tree can fold its folder away from the file's own right-click menu — a long listing that leaves the folder row out of sight no longer has to be scrolled back to

### Fixed

- Page Break Preview follows Excel when a sheet is fitted to a page count: a sheet fitted to one page wide shows and prints as one page wide even when the file still stores a column break, and a sheet with a fitted height ignores row breaks the same way. Such a sheet used to gain a stray vertical break and twice the pages

## [1.0.31] - 2026-11-23

### Added

- The file tree folds from its menus: a folder can be expanded or collapsed from its right-click menu, along with everything below it, and the ⋯ menu at the top of the tree expands or collapses every root at once. A large folder opens without leaving the window stuck, and the folders left open come back on the next launch

### Fixed

- A workbook read again with Ctrl+R now takes the new file's row heights and column widths; the previous file's sizes used to stay in force. Heights and widths you dragged or fitted yourself still win over the file's

## [1.0.30] - 2026-11-20

### Fixed

- A cell whose words carry two colours now draws both when the workbook writes its strings inline rather than into Excel's shared-string table; the second colour used to be dropped and the whole value came out in one

## [1.0.29] - 2026-11-20

### Added

- Search reads regular expressions: the `.*` toggle beside the case and whole-cell switches treats what you type as a pattern. Whole-cell anchors it to the value, the case switch still applies, and a pattern that does not compile finds nothing rather than failing
- Undo and redo over everything the session changes by hand: fonts and colours, marks, hidden sheets, hidden rows and columns, dragged or fitted column widths and row heights, and shapes dragged aside. Ctrl+Z takes a step back, Ctrl+Y or Ctrl+Shift+Z puts it back, and the two buttons beside the File menu do the same; scrolling, zooming, freezing, splitting and filtering are not edits and stay out of the history
- A file tab's menu can close every tab to its left, and — for a workbook under one of the folder tree's roots — copy its path relative to that root
- Ctrl+R reads the workbook again from disk instead of reloading the window, so a file that changed underneath is picked up without closing anything

## [1.0.28] - 2026-11-19

### Added

- A folder in the file tree can be read again from its right-click menu: a workbook added under it appears at once, without going back to the header's refresh, and the tree keeps its scroll position
- Recent files on the start page can be removed from their row with the trash under the pointer; a pinned workbook leaves both lists, and the file itself is untouched

### Improved

- The active file tab wears the same white ground and green underline as the sheet tabs, so the workbook you are reading stands out among many

### Fixed

- A cell whose font is one colour and whose text has a stretch that restates only its font now draws that stretch in Excel's default ink — two-tone text Excel shows no longer comes out one colour
- Clicking a workbook in the file tree that is already open now brings its tab into view, instead of leaving it past the edge of a full tab strip

## [1.0.27] - 2026-11-18

### Added

- The start page's three columns can be shown and hidden from the View menu — file tree, recent folders, recent files. A hidden column gives its width to the ones still showing
- A file tree row's menu can copy the workbook's file name, absolute path or path relative to its root; folders offer the two paths only
- The left-hand sheet list has a right-click menu: unhide, hide, copy the sheet name, tab colour, and pin or unpin

### Improved

- The View menu is grouped into a reading view and the start page, since a panel can belong to just one of them
- Right-click menus follow one order across the app — the entry's own action, then copy, then its location, then organising, with anything destructive last; the file tree and the file tabs now read the same
- Right-clicking a surface with no menu of its own no longer brings up the webview's browser menu; text fields keep theirs

## [1.0.26] - 2026-11-16

### Added

- Right-clicking a cell now brings a mini formatting toolbar beside the menu — font, size, alignment, bold/italic/underline, and the fill and font colours. It follows the menu, and stays usable while the menu is open
- A cell's right-click menu can copy its reference (`D5`, `D5:F9`), show or hide its note, open its drop-down list, and search for its value

### Improved

- The ribbon's fill colour now sits beside the font colour in the Font group, as Excel has it
- The colour picker matches the current Excel palette: square swatches, wider gutters, and an orange outline around the hovered and selected colours
- The open workbook's row in the file tree is highlighted clearly enough to spot after locating it

### Fixed

- A centred value wider than its cell now spills into the empty cells on both sides, as Excel does, instead of being cut at the cell's edge
- Merged cells are one cell again when selecting: a drag, Shift+click or Shift+arrow no longer splits a merge, a selection grows to cover every merge it touches, the arrow keys step past a merged cell, and the focus highlight and row/column headers cover the whole merged region

## [1.0.25] - 2026-11-16

### Added

- A workbook's row in the tree can be right-clicked: open the file in its default program, or show it in File Explorer with the file selected
- A folder's row — a subfolder or a root — opens the folder itself in File Explorer

## [1.0.24] - 2026-11-16

### Added

- A root folder in the tree can be shown under a name of your own: hover its row for the pencil, or right-click it and choose Rename. The folder's own name and path stay in sight on the line under the alias, and nothing is renamed on disk
- Search results fold and unfold by folder, the same way the tree does

### Improved

- The start page's tree leaves out the locate button and the ⋯ menu, both of which need an open workbook to act on

## [1.0.23] - 2026-11-14

### Added

- The tree shows where the open workbook sits: the crosshair in its title line opens the folders above it and brings its row into sight. The ⋯ menu's "Auto-locate the open workbook" makes every workbook do that as it opens — off by default

## [1.0.22] - 2026-11-14

### Added

- The folder tree finds workbooks by name: the magnifier in its title line turns it into a box, and what you type sweeps every root at once — folders the tree has never been opened down to included. The hits keep the folders they were found in, drawn as the tree draws them, and a click opens the workbook

### Improved

- The tree's title-line buttons are always in sight rather than waiting for the pointer, and a workbook now opens with the tree already beside it — the View menu's switch still puts it away

## [1.0.21] - 2026-11-14

### Added

- A folder tree of your own: add the folders your workbooks live in, open them a level at a time, and open any workbook in them with a click. It sits in the start page's left column and, with a workbook open, in a column of its own beside the grid — switched on and off from the new View menu or the ribbon's View group

### Fixed

- A shape the file draws without a fill came out as a black rectangle with its text lost inside it: the colour that ends a paragraph was being read as the shape's own fill
- A right-aligned value with no wrap runs on into the empty cells to its left, the way Excel spills it, instead of being cut off at the column's edge. Numbers and dates stay put — Excel draws them as ### when they do not fit

## [1.0.20] - 2026-11-12

### Improved

- The file tab's right-click menu answers to letters the way Excel's menus do: R reloads the workbook and C closes the tab, each underlined in the item it belongs to. Pressing the letter works while the menu is open, wherever the pointer is

## [1.0.19] - 2026-11-12

### Fixed

- A sheet that leaves its formulas to Excel now shows them. A generated workbook can store a formula with no value beside it, and those cells came out blank — a numbered list stopped partway down. Formulas that depend on nothing but their own cell, which is how a generated sheet numbers its lines, are now worked out
- A row the file gives no height for is fitted to its wrapped text, the way Excel fits it when it opens the sheet. Those rows used to stay at the default height, with the text running over the row below. Wrapped text now also breaks where Excel breaks it — after a hyphen and around Japanese characters, with a run of Latin text kept whole — so a long path is no longer cut in the wrong place

## [1.0.18] - 2026-11-05

### Fixed

- The filter on a sheet opens over its whole table again: a workbook that stores only the header row as the filter's range used to leave the drop-down with nothing in it, and ticking a value hid no rows. The range now runs down the table the way Excel opens it
- A filter button on a merged header reads the column its title sits in: the button is drawn at the right edge of the merged region, but the values belong to the left-most cell, so the list was empty and it filtered the wrong column

## [1.0.17] - 2026-11-02

### Fixed

- A note stays on its own cell when the sheet has fixed rows or columns: the box and its leader used to slide away by the distance scrolled, so it opened over other columns

## [1.0.16] - 2026-11-01

### Fixed

- At a zoom below 100%, some cell borders no longer go missing: a table left at 85% used to lose a handful of its rules — often exactly the one closing a column — while the rest stayed

## [1.0.15] - 2026-10-29

### Fixed

- The font-colour button colours the cell in front of you again: a stretch of text picked inside an open cell no longer claims the next press once that cell is closed
- A fixed sheet keeps its place in the list instead of vanishing from it — the fixed block at the top is a shortcut, and the sheet still appears where the workbook has it
- Long sheet names shorten with an ellipsis instead of widening the sidebar and pushing the pin button out of reach; the full name shows on hover and returns as the sidebar is dragged wider

## [1.0.14] - 2026-10-29

### Fixed

- Pressing the dropdown arrow on a list-validated cell no longer jumps the selection to the cell beside it
- Alt+Down opens a list-validated cell's choices, from the sheet and from the cell's open text alike, and the arrow keys walk them
- Ctrl+Shift+arrow carries the selection on a stretch at a time instead of staying put after the first press

## [1.0.13] - 2026-10-28

### Added

- A font-colour button in the Font group: the A paints what is selected with the colour it holds, the caret beside it opens a palette, and "Automatic" takes the colour back off. Nothing is written to the file, and closing the tab forgets it
- With a cell open, the colour can go on just the words selected inside it, leaving the rest of the value alone

### Improved

- Pressing a button on the ribbon no longer closes the cell being read; the field stays open

### Fixed

- The field over a cell is placed by the number of lines the value actually takes, so a wrapped or merged cell no longer opens with a band of white and a scrollbar
- The formula bar no longer opens with a blank line: the chevron floats over the value's top right corner instead of taking a row, and the first line no longer sits flush against the top
- A colour shows in the open field as soon as it is applied, rather than only after moving to another cell, and the caret is left at the end of what was coloured

## [1.0.12] - 2026-10-28

### Added

- The row and the column of the selected cell can be shaded, so a cell a search turned up can be placed at a glance. It is the crosshair button in the View group, and it is on by default
- A search hit, a Go To target and a reference typed into the name box light their row and column whether or not that button is on — arriving somewhere you did not choose is exactly when the mark earns its keep. Moving the cursor by hand hands the question back to the button

### Improved

- A workbook's tab menu now opens with reading the file again and getting at its name, path or folder, and keeps the four closing commands together at the foot, with "close all" behind a rule of its own

## [1.0.11] - 2026-10-27

### Added

- A workbook's tab now closes the others from its right-click menu: just that one, the others, the ones to its right, or all of them

### Fixed

- Flow-chart symbols are drawn at the size the file gives them. A symbol whose box was 134×64 came out a few pixels across, so its label sat on the cells underneath
- With the window split, the shapes belong to their own pane: scrolling one pane no longer leaves them behind, and a shape across the split line shows on both sides of it
- A zoom belongs to the sheet it was set on, so switching sheets — or opening another workbook — no longer carries it along
- Dates are written the way the file and Windows ask: a sheet formatted `yyyy/m/d` no longer reads `10/26/2026`, and where the file leaves the format to Windows, Windows' own short date is used
- At 125% and 150%, filled cells no longer show a hairline seam between them, which made every one of them look outlined
- In page-break preview, filling a whole row no longer paints over the grey outside the print area

## [1.0.10] - 2026-10-26

### Added

- The fixed sheets in the sidebar's list can be dragged into the order you want them in; the rest of the list keeps the workbook's own order

### Improved

- The start page's two columns are one height whatever they hold, and scroll as a whole — the fixed run stays at the top of its column while the rest goes by
- The start page's history is listed in full: the "More" step before the list would scroll is gone

## [1.0.9] - 2026-10-26

### Added

- The sheet list on the left keeps the sheets you fix at its top, under a heading of their own: a workbook of many sheets no longer means hunting for the same two every time. A fixed sheet is remembered for its workbook, and nothing in the file changes

### Improved

- A fixed sheet is the same gesture as a fixed workbook: the heading over the fixed ones, the most recently fixed at the top, and the pin showing under the pointer and staying once it is fixed
- The start page's two columns scroll at one height, so their two lists no longer end at different points

## [1.0.8] - 2026-10-23

### Added

- A ribbon under the file tabs: view (sidebar, sheet tabs, freeze, split), font (family, size, bold, italic, underline), alignment, the review fill, and data (filter, outline). Its edits last for the session and are never written back to the file
- Excel's split view: every row band and column band gets its own scrollbar, drawn in the sheet tab row while the tabs are shown; a split across rows only, or columns only, gives the two panes it should, and a split saved in the file opens as one
- The keyboard a sheet is read with: Shift+Space and Ctrl+Space take a whole row or column, Ctrl+Shift+Home/End carry the selection to the sheet's ends, Enter and Tab step the cursor, Alt+PageUp/PageDown move a screen sideways, Ctrl+Tab walks the open workbooks, Ctrl+B/I/U set the selection's bold, italic and underline, Ctrl+Shift+L switches the filter, and F5 opens Go To
- The list the sheet tab arrows open now has a filter: type part of a name to narrow it, and Enter takes the first match
- The start page keeps folders of its own: pin the folder a workbook was opened from, and remove one together with the workbooks it holds
- The font list is every font installed on this machine, not a fixed handful
- A double press on the empty part of the file tab strip opens another workbook, as the "+" beside it does

### Improved

- Hover hints are the app's own: they show at once instead of after the system's pause, look like the rest of the app, and never stand between the pointer and the control under it
- The start page separates what is fixed from what was opened lately, and its shortcut list reads in three columns

### Fixed

- Ctrl+F with the search panel already open puts the cursor back in its field instead of closing the panel
- In page break preview a merged block no longer shows a pale outline around itself at 125% and 150% zoom

## [1.0.7] - 2026-10-22

### Added

- A workbook opens where it was left: the same sheet, view, zoom and cursor, instead of always the first sheet at A1
- Conditional formatting for date periods — today, yesterday, this week, last month and the rest — is drawn as Excel draws it
- Justified and distributed text spreads across the cell, and accounting underlines run the whole width of the cell
- A workbook that replaces Excel's indexed colours gets its own palette, and a cell marked right-to-left is laid out that way

### Improved

- Each of the thirteen border styles draws its own pattern; six dashed variants used to share one
- The row-number column widens as the visible row numbers gain digits

### Fixed

- A negative data bar is drawn black unless the file names a colour; it used to take the positive bar's colour

## [1.0.6] - 2026-10-22

### Improved

- A filter column's drop-down lists the values the other columns' filters leave on screen, as Excel does, instead of the whole column

### Fixed

- An in-cell list whose values the file escapes as character references now opens, and a list that names its range (a defined name such as `対象`) offers that range's values
- The in-cell drop-down arrow sits on the cell's right edge, along the bottom, as Excel draws it — and the press that opens the list follows it there
- A workbook with saved custom views opens at its own frozen rows, scroll position and column widths rather than at the last saved view's, and draws the filter buttons Excel shows
- A narrow filter header keeps its text instead of cutting it down to the few pixels left beside the button

## [1.0.5] - 2026-10-22

### Added

- The Unhide dialog filters the list and can bring several sheets back at once: Shift-click takes a run of names, everything picked returns together, and the last one picked becomes the current sheet

### Improved

- Hairline borders are dotted, the way Excel draws them, and a dashed or dotted edge keeps its rhythm from cell to cell instead of joining two dots into a wider one
- A filter button is drawn only on the columns the file gives one — a merged header carries a single button at its right edge — and it never grows past its row

### Fixed

- A sheet with a fixed print scale whose print area is wider than the paper now breaks pages where Excel breaks them
- The page number in Page Break Preview is the size Excel draws it, and shrinks to stay inside a narrow or short page
- A gridline no longer shows through the gaps of a dashed or dotted border

## [1.0.4] - 2026-10-21

### Added

- Outline groups as Excel draws them: the bracket beside the rows or columns a group holds, the +/− button on its summary line, and the level buttons in the corner of the gutter that step through the levels a sheet has — a change that lasts for the session only
- Page Break Preview now breaks pages where Excel breaks them: the paper, the margins, the print scale and the rows and columns repeated on every page are read from the file; a break the paper makes is drawn as Excel's dashed rule, one placed by hand as a solid rule, and every page carries its number across the middle
- The square in the top-left corner now selects the whole sheet, as it does in Excel

### Fixed

- A row or column scrolled under the header no longer draws its rule across the top-left corner and the grouping gutter — the header covers them, and a separator stays inside its own band
- A filter button no longer floats on top of a frozen row or column
- A sheet that only asks to fit one page is no longer split into four: a fit with no page count named means one page, which is what the file leaves out when it means one

## [1.0.3] - 2026-10-20

### Added

- Pattern fills — Excel's hatches — on cells and on shapes: a cell's pattern is pinned to the sheet and scales with the zoom, a shape's to its own corner and at a fixed size
- Radial gradient fills, drawn along the gradient's own path: through the corners of a circle, the edges of a rectangle, or an ellipse for any other shape
- Notes: the red corner mark on a cell that has one, the note's text and Excel's leader on hover, and a Comments list in the sidebar that shows an entry's note in the sheet
- A shape can be dragged aside to see the cells it covers; the move lasts until the file is closed and is never written back
- A sheet opens at the view the file was left at — its zoom and its first visible cell, frozen panes included

### Fixed

- Zooming out paints the whole window: the right and bottom of the sheet no longer keep the previous zoom's scale, and the row and column labels and the cells behind them follow the zoom across the full view

## [1.0.2] - 2026-10-20

### Added

- Diagonal borders, drawn corner to corner — across the whole region when the cell is merged
- Superscript and subscript text at Excel's own size and offset: two thirds of the font size, raised half an em or lowered a fifth
- A column the file itself closes with a filter such as "greater than 20" shows Excel's funnel and blue row numbers
- A file tab's right-click menu groups the copies under one submenu, opens the workbook with whichever app the system uses for it, and ends with the file's location
- Copying, or failing to open a file or its folder, now says so in a notice at the corner of the window

### Fixed

- A row's stored style now applies only when the file marks the row custom, as Excel does

## [1.0.1] - 2026-10-20

### Added

- A sheet tab's right-click menu copies the sheet's name, ready for a message or a bug report
- A file tab's right-click menu opens the workbook's folder with the file selected — the item Excel's own workbook tab carries

### Fixed

- A filtered column's button draws Excel's own mark again: the funnel high on the right with a small caret under its left, instead of a centred funnel with the caret directly beneath it

## [1.0.0] - 2026-10-19

SheetLens opens a workbook and draws what Excel draws — the grid, the text in
its cells, and the shapes and pictures above them — without opening Excel.

### Added

- `xlsx`, `xlsm`, `xls`, `xlsb` and `ods` workbooks; the older formats have no zip to read, so they fall back to plain defaults
- A grid drawn from the workbook's own XML, not from a spreadsheet library: column widths, row heights and merged regions at the sizes Excel gives them
- Cell styling as Excel draws it: borders, fills, fonts, alignment (centre-across included), indent, wrapped, shrunk and spilling text, and Excel's own number formats
- Rich text with a run's own bold, italic, underline, strikethrough, face or size inside a single value, each run overriding the cell's own decoration
- Text turned in its cell — 90°, 180°, and one character under the next — placed where Excel puts it
- Rows and columns the file hides take no room and their headings are not drawn, so the numbering jumps exactly where Excel's does
- Sheets as Excel shows them: hidden sheets, tab colours, groups hidden together, and frozen rows and columns that stay while the rest scrolls
- A tab strip that behaves like Excel's: file tabs drag to reorder and close on a middle click, sheet tabs drag to move, a “…” at either end reaches the ones that no longer fit, a tab's right-click copies its name or path, and a sheet tab's name opens on double-click to select and copy
- The start page: recently opened and pinned workbooks, a list of the app's shortcuts, and a way to forget an entry or clear the list
- Several workbooks open at once, each with a File menu, reload, a full list when the strip overflows, and the sheet count in the status bar
- Selection by cell, row, column and block, with Ctrl for several regions and Shift for a run; Ctrl+A; the name box lists the areas, the status bar counts them, and Ctrl+C copies them all in Excel's format
- The name box and Go To take a reference or a defined name, another sheet's included
- Excel's formula bar, which also expands to show a value too long for its cell
- A double-click or F2 opens a cell's value over the grid, selectable and copyable without leaving the sheet
- Column widths and row heights drag from a heading's border, and a double-click fits them to their content; both are kept while the workbook is open
- Search a sheet or the whole workbook; the arrow keys walk the results, and the field offers the words searched this session
- Column filters with Excel's own button on the header, a distinct-value list, the count of hidden rows in the status bar, and blue row numbers where the filter is working
- Conditional formatting for formula, comparison, text, duplicate, rank and average rules, plus colour scales, data bars and icon sets
- A validation list opens in the cell, and an input prompt shows Excel's note beside it
- Shapes from ECMA-376's 187-preset table and from geometry the file supplies: groups, crops, fills and gradients, line joins, connectors and arrows, and text with its own font, size, colour and paragraph direction
- Pictures above the grid, drawn through their crop
- Reader-side marking that is never written back: a paint-bucket fill from Excel's palette, and hidden rows, columns and sheets
- Excel's view control: Page Break Preview with the print area shaded and boxed, and Ctrl+wheel zoom on Excel's steps
- Large workbooks open and switch sheets without freezing the window
- English, Chinese and Japanese, chosen from the system
- A portable Windows build that updates itself from signed releases
