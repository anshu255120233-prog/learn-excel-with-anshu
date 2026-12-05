# Practical Simulator: developer guide

A full-screen, Excel-like worksheet that runs entirely in the browser. No build step, no libraries,
no server. Everything is plain HTML, CSS and JavaScript.

## Files (upload all of them to the SAME folder as index.html)

| File | What is inside |
| --- | --- |
| `simulator.html` | Page markup only: top bar, menu bar, ribbon, formula bar, grid container, tabs |
| `simulator.css` | All styles. Colours are CSS variables, with a dark theme; `@media` blocks adapt to phone and tablet |
| `simulator-engine.js` | Formula parser, evaluator, worksheet functions, Excel-style reference adjustment. No DOM access |
| `simulator-sheet.js` | Workbook state, grid rendering, selection, editing, insert/delete rows and columns, clipboard, undo/redo, dialogs, tabs, mouse/touch/keyboard handling |
| `simulator-lab.js` | Formula suggestions, click-to-insert references, fill handle, ƒx list, status-bar statistics, column resize, sample datasets |
| `simulator-menus.js` | Menu bar, conditional formatting, filters, data validation, dropdowns, checkboxes, sorting, data cleanup, CSV |
| `simulator-extras.js` | Merge, borders, Format as Table, Text to Columns wizard, Paste Special, fill down/right, hide, more functions |
| `simulator-objects.js` | Font size, row height, case, Flash Fill, named ranges, charts, pivot tables, images, shapes, pen |
| `simulator-main.js` | Start-up code (runs last) |

The scripts are classic scripts that share one global scope and must load in the order written in
`simulator.html`. If you add a file, put its `<script>` tag before `simulator-main.js`.

## Data model

```
workbook = { sheets: [sheet, ...], names: { SALARY: { sh: "Sheet1", ref: "E2:E9" } } }
sheet    = { name, d, f, w, rh, mg, cf, flt, fon, frz, hr, hc, ob, pv }
```

* `d`: cell contents as the user typed them, keyed by address: `{ "A1": "Name", "E11": "=SUM(E2:E9)" }`
* `f`: formatting per cell: `{ b, i, u, s, w, fs, bg, c, al, n, dp, bd, cb, dv }`
* `mg` merges, `cf` conditional-format rules, `flt`/`fon` filter, `frz` freeze, `hr`/`hc` hidden rows/columns,
  `w`/`rh` custom column widths and row heights, `ob` floating objects (charts, images, shapes), `pv` pivot definition.

The workbook is saved to `localStorage` under the key in `STORAGE_KEY`.
Undo and redo keep JSON snapshots of the whole workbook (`takeSnapshot`, `pushUndo`).

## How reference adjustment works (the Excel part)

`applyStructureChange(axis, at, n)` runs on every row/column insert or delete. It rewrites every formula
in every sheet with `adjustFormula`, using the same rules as Excel: a reference to a deleted cell becomes
`#REF!`, a range shrinks, `$` is respected, and references on other sheets are only touched when they
point at the edited sheet. Merges and named ranges are adjusted at the same time.

## Common changes

**Add a worksheet function:** add it to `FUNCTIONS` in `simulator-engine.js` (or `Object.assign(FUNCTIONS, ...)`
in `simulator-extras.js`), add its syntax text to `FUNCTION_SYNTAX`, and its name to `FUNCTION_CATEGORIES`.

**Add a menu item:** add `["Label", "actionName"]` to the right list in `MENU_BAR` (`simulator-menus.js`) and
define `actions.actionName = () => { ... }`. Use `pushUndo()` before changing data, then `renderGrid()` and
`saveWorkbook()`.

**Add a keyboard shortcut:** add a branch in the main `keydown` handler (end of `simulator-sheet.js`) and
list it in `SHORTCUTS` so it appears in the searchable help (F1).

## Known limits

* The grid is A1:Z100 (`NUM_COLS`, `NUM_ROWS`). Every cell is a real DOM element, so going to thousands of rows
  needs virtual scrolling (render only the visible rows).
* Charts, images and shapes do not move when rows or columns are inserted above them.
* Pivot tables are snapshots: use Data, Refresh pivot after the source data changes.
* The workbook lives in browser storage (about 5 MB). Many large images can exceed it.

## Selecting several rows, columns and cells

| How | What happens |
| --- | --- |
| Click or drag on row numbers / column letters | One row or column, or a block of them |
| `Shift` + click | Extend the current selection |
| `Ctrl` / `Cmd` + click (or drag) | **Add** another row, column, cell or block (rows 2, 4 and 7-9 at the same time). Click a picked one again to remove it |
| `Shift+Space` / `Ctrl+Space`, then `Shift+Arrow` | Whole rows / columns, extended with the keyboard |
| Phone: **☑ Select mode**, then tap row numbers / column letters | Each tap **adds** that row or column; tap again to remove; drag to add a block |

Delete rows/columns, Clear, Bold/format and Hide work on every picked range at once, and the formulas are
adjusted exactly like Excel does (`selectedRanges`, `rowSpans`, `deleteRowsOrColumns` in `simulator-sheet.js`).

## Touch screens (Android)

* The whole ribbon (every group: Merge, Borders, Table, Chart, Pivot, ...) is **one swipeable strip** on phones
  (`@media` block "Phones" at the end of `simulator.css`). It also applies to phones using "Desktop site" mode.
* Drag on a **row number** or **column letter** to select several rows or columns. Those strips do not scroll,
  so the drag is used for selecting (`touch-action: none`).
* The **☑ Select mode** button (next to the name box) makes dragging over cells select a range instead of scrolling.
  Dragging near an edge scrolls the sheet automatically (`autoScrollTick`).
* **Long-press** a cell, row number or column letter for the context menu. The bottom bar has undo, redo,
  cut, copy, paste, insert and delete.
* **Zoom:** pinch to zoom the page, or use the **− 100% +** buttons in the status bar (25% to 400%, sheet only).
  `Ctrl` + mouse wheel (or a trackpad pinch) zooms the sheet on a laptop.
* **Font size:** type any size from 1 to 400 in the size box, or step with A▲ / A▼ (`FONT_SIZES` in `simulator-menus.js`).
* Phones in landscape get a compact layout: the bottom bar is hidden and the ribbon strip is used instead.

Layout of the learning site itself (header, cards) is in `style.css`, in the "Responsive layout" block at the end.
