# Changelog

## 0.2.8

### Changed
- **Manual save only (no auto-save).** Spreadsheets are no longer overwritten automatically when VS Code Auto Save is enabled. Use the new **Save** button in the editor tab bar or toolbar (or `Cmd+S` / `Ctrl+S`) to save changes.

### Fixed
- Conditional formatting rules using "Text that contains" (`containsText` and related text/blank/error rules) now render their fill and text colours when loaded from Excel files.

## 0.2.7

### Fixed
- Editing a cell now looks like the cell: white with black text in paper mode, and the cell's own fill, text colour, font and alignment when it has them. It used to take the colour theme's input box colours.

## 0.2.6

### Added
- **Form controls are kept when saving.** Checkboxes, buttons, dropdowns and other form controls stay in the workbook, still linked to their cells and macros. They don't move when rows or columns are inserted or deleted.

### Changed
- Sheets open in paper mode (white, like Excel) by default. Switch it off with the page button or `excelReader.paperMode`.

### Fixed
- Workbooks with cell notes no longer warn that form controls will be removed.
- Workbooks with ActiveX controls or header and footer pictures now warn that saving removes them.

## 0.2.5

### Added
- **Copy and paste keep the formatting.** Pasting a range copied in Excel Reader, into any sheet or workbook, brings its fill, font, borders, number format and alignment, with exact values. A small block pasted over a larger selection repeats to fill it. Copies also carry a formatted version, so colours survive pasting into Excel, Google Sheets or Word. Formulas paste as their results.

### Fixed
- Column letters no longer vanish after Z when zoomed out. Narrow columns and short rows are labelled every few lines instead, like a chart axis.

## 0.2.4

### Improved
- **Smooth when zoomed out.** Fills, patterns, borders and gridlines are painted on a canvas, and only cells with text are page elements. A large Gantt sheet at 25% zoom went from 30–70 ms per frame (with stalls of 300 ms) to the display's refresh rate.
- Column letters and row numbers are left out when a column or row is too small to show them, as in Excel.

## 0.2.3

### Improved
- **Smoother scrolling.** Cells are kept between frames on a layer that moves as you scroll, so each frame only draws the cells coming into view. On a large Gantt-style sheet, frames went from about 20 ms to the display's refresh rate.
- Sheet data is sent from the extension about five times smaller (each style is sent once), so files open and refresh after edits faster.

### Fixed
- Formulas without a saved result (typed in the editor, or saved by a tool that doesn't calculate) now show their calculated value instead of the formula text, when they use supported functions.

## 0.2.2

### Added
- **Cell borders** are drawn: thin, medium, thick, dashed, dotted and double, in the file's colours.
- **Patterned fills** (hatched, striped, dotted and so on) are drawn, such as dark weekend columns in a Gantt chart.
- **Sizing matches Excel on your computer.** On a Mac, sheets are drawn at Excel for Mac's size, 25% smaller than Excel for Windows. Change it with `excelReader.sizing`.

### Fixed
- Theme colours come from the file's own theme, so a header that is navy in Excel is no longer grey.
- Lighter and darker theme shades ("White, darker 15%" and so on) are calculated the way Excel does.
- A conditional fill now replaces a cell's patterned fill, as in Excel.
- Column letters shrink with zoom, so they no longer overlap at small zoom levels.

## 0.2.1

### Fixed
- Saving could scramble cell formatting: a cell whose highlight or text colour was undone (or cleared) after an earlier save could come back bold, filled or in a different number format, because a style number from the previous save was reused.
- Undoing a cell edit, highlight or row/column resize made before a row or column insert/delete (that was itself undone) no longer leaves the change in place or strips formatting from other cells.

## 0.2.0

### Added
- **Conditional formatting**: rules written as formulas or as "cell value is …" comparisons are evaluated, so Gantt bars, "today" markers and status colours show as in Excel. Supports `TODAY`, `AND`/`OR`/`IF`, date functions, comparisons, arithmetic, `SUM`/`MIN`/`MAX` and text search.
- **Zoom**: opens at the zoom saved in the file. Change it with the − / + control in the bottom-right, Ctrl/Cmd + scroll, or a trackpad pinch.
- **Freeze ▾ menu**: freeze the selected rows or columns, freeze above and left of a cell, freeze the top row or first column, or unfreeze. **Collapse/Expand Locked Rows and Columns** folds a large frozen area away. **Reset View** goes back to the file's own settings.
- **Hide / unhide rows and columns** from the right-click menu, view only.
- **Paper mode**: shows the sheet on white like Excel, whatever your colour theme (`excelReader.paperMode`).
- Gridlines are hidden when the file hides them.

### Fixed
- Text in large fonts, such as titles, now overflows into empty neighbouring cells instead of being cut off.
- Double-clicking a cell now opens it for editing reliably.
- Highlighting a whole column no longer spreads to neighbouring columns that share a merged cell.
- Fill colours on empty cells, whole rows and whole columns now display.
- The Freeze and paper-mode buttons respond to clicks while they're switched on.

None of the view controls change the file.

## 0.1.0

- First release: view and edit `.xlsx`, `.xlsm`, `.csv` and `.tsv` files in a theme-aware grid. Edit values and formulas, insert and delete rows and columns, manage sheets, set fill and text colours, and resize rows and columns. Includes undo/redo, save, revert and hot-exit backups. VBA macros in `.xlsm` files are kept when saving.
