/**
 * simulator-sheet.js
 * Sheet UI: workbook state, grid rendering, selection, cell editing, row/column insert and delete,
 * clipboard, formatting, dialogs, sheet tabs, context menu, pointer (mouse and touch) and keyboard handling.
 *
 * Learn Excel with Anshu: Practical Simulator. Load order is set in simulator.html;
 * these are plain scripts that share one global scope.
 */

const qs = (s) => document.querySelector(s),
  qsa = (s) => [...document.querySelectorAll(s)],
  STORAGE_KEY = "lw-sim-v2",
  gridScroller = qs("#wrap"),
  cellEditor = qs("#ed"),
  formulaInput = qs("#fb"),
  nameBox = qs("#nb"),
  gridTable = qs("#g");
let selection = {
    ar: 1,
    ac: 0,
    r1: 1,
    c1: 0,
    r2: 1,
    c2: 0,
    k: "cell",
  },
  undoStack = [],
  redoStack = [],
  copiedCells = null,
  isEditing = false,
  editCell = null,
  cellElements = [],
  dragState = null,
  lastTapTime = 0,
  longPressTimer = 0,
  saveTimer = 0;
const takeSnapshot = () =>
    JSON.stringify({
      wb: workbook,
      ai: activeSheetIndex,
    }),
  cellAddress = (r, c) => colLetter(c) + r,
  rawValue = (r, c) => activeSheet().d[cellAddress(r, c)] || "",
  formatFor = (k) => activeSheet().f[k] || (activeSheet().f[k] = {});
function loadWorkbook() {
  try {
    const o = JSON.parse(localStorage.getItem(STORAGE_KEY));
    if (o && o.wb && o.wb.sheets.length) {
      workbook = o.wb;
      activeSheetIndex = Math.min(o.ai || 0, workbook.sheets.length - 1);
      return;
    }
  } catch (e) {}
  workbook = createSampleWorkbook();
  activeSheetIndex = 0;
}
function saveWorkbook(now) {
  clearTimeout(saveTimer);
  const go = () => {
    try {
      localStorage.setItem(
        STORAGE_KEY,
        JSON.stringify({
          wb: workbook,
          ai: activeSheetIndex,
        }),
      );
    } catch (e) {}
  };
  now ? go() : (saveTimer = setTimeout(go, 300));
}
function pushUndo() {
  undoStack.push(takeSnapshot());
  if (undoStack.length > 60) undoStack.shift();
  redoStack = [];
}
function restoreSnapshot(s) {
  const o = JSON.parse(s);
  workbook = o.wb;
  activeSheetIndex = o.ai;
  calcCache = {};
  renderSheetTabs();
  applyColumnWidths();
  renderGrid();
  paintSelection();
  saveWorkbook();
}
const undo = () => {
    if (undoStack.length) {
      redoStack.push(takeSnapshot());
      restoreSnapshot(undoStack.pop());
    }
  },
  redo = () => {
    if (redoStack.length) {
      undoStack.push(takeSnapshot());
      restoreSnapshot(redoStack.pop());
    }
  };
function showToast(m, lbl, fn) {
  let t = qs("#toast");
  if (t) t.remove();
  t = document.createElement("div");
  t.id = "toast";
  t.setAttribute("role", "status");
  t.innerHTML = `<span></span>${lbl ? `<button>${lbl}</button>` : ""}`;
  t.firstChild.textContent = m;
  document.body.appendChild(t);
  if (lbl)
    t.querySelector("button").onclick = () => {
      fn();
      t.remove();
    };
  setTimeout(() => t.isConnected && t.remove(), lbl ? 7000 : 2200);
}
/* grid */
function buildGrid() {
  let h =
    columnGroupHtml() +
    '<tr><th class="cn" data-all></th>' +
    Array.from(
      {
        length: NUM_COLS,
      },
      (_, c) => `<th class="ch" data-c="${c}">${colLetter(c)}</th>`,
    ).join("") +
    "</tr>";
  for (let r = 1; r <= NUM_ROWS; r++)
    h +=
      `<tr><th class="rh" data-r="${r}">${r}</th>` +
      Array.from(
        {
          length: NUM_COLS,
        },
        (_, c) => `<td data-r="${r}" data-c="${c}"></td>`,
      ).join("") +
      "</tr>";
  gridTable.innerHTML = h;
  cellElements = [];
  const rows = gridTable.rows;
  for (let r = 1; r <= NUM_ROWS; r++) {
    cellElements[r] = [...rows[r].cells].slice(1);
  }
}
function paintSelection() {
  const s = selection,
    ranges = selectedRanges(),
    inside = (r, c) => ranges.some((q) => r >= q.r1 && r <= q.r2 && c >= q.c1 && c <= q.c2);
  for (let r = 1; r <= NUM_ROWS; r++)
    for (let c = 0; c < NUM_COLS; c++) {
      const td = cellElements[r][c];
      td.classList.toggle("sel", inside(r, c) && !(r === s.ar && c === s.ac));
      td.classList.toggle("act", r === s.ar && c === s.ac);
    }
  qsa("#g th.hl").forEach((x) => x.classList.remove("hl"));
  for (const q of ranges) {
    for (let c = q.c1; c <= q.c2; c++) gridTable.rows[0].cells[c + 1].classList.add("hl");
    for (let r = q.r1; r <= q.r2; r++) gridTable.rows[r].cells[0].classList.add("hl");
  }
  nameBox.value =
    ranges.length > 1
      ? ranges.map(rangeToText).join(",")
      : s.r1 === s.r2 && s.c1 === s.c2
        ? cellAddress(s.ar, s.ac)
        : cellAddress(s.r1, s.c1) + ":" + cellAddress(s.r2, s.c2);
  syncFormulaBar();
  placeFillHandle();
  if (typeof syncFontSizeBox === "function") syncFontSizeBox();
}
function syncFormulaBar() {
  if (document.activeElement !== formulaInput) formulaInput.value = rawValue(selection.ar, selection.ac);
}
/* ----- Selecting several ranges: Ctrl/Cmd+click on a desktop, or taps in Select mode on a phone ----- */
let extraRanges = []; // ranges picked earlier; `selection` is always the one picked last
const selectedRanges = () => [...extraRanges, selectionRect()];
/* Merge overlapping or touching [from, to] spans, so rows 2-3 plus row 4 become 2-4. */
function mergeSpans(spans) {
  const sorted = spans.map((x) => [...x]).sort((a, b) => a[0] - b[0]),
    out = [];
  for (const x of sorted) {
    const last = out[out.length - 1];
    if (last && x[0] <= last[1] + 1) last[1] = Math.max(last[1], x[1]);
    else out.push(x);
  }
  return out;
}
const rowSpans = () => mergeSpans(selectedRanges().map((q) => [q.r1, q.r2]));
const colSpans = () => mergeSpans(selectedRanges().map((q) => [q.c1, q.c2]));
const countSpans = (spans) => spans.reduce((n, x) => n + x[1] - x[0] + 1, 0);
const kindOfRange = (q) =>
  q.c1 === 0 && q.c2 === NUM_COLS - 1 ? "row" : q.r1 === 1 && q.r2 === NUM_ROWS ? "col" : "cell";
/* `dropCells`: on a phone, starting to pick rows / columns replaces a plain cell selection instead of keeping it. */
function addToSelection(el, dropCells = false) {
  if (el.dataset.all !== undefined) return;
  const r = +el.dataset.r,
    c = el.dataset.c !== undefined ? +el.dataset.c : null;
  let q;
  if (el.tagName === "TD") q = { r1: r, r2: r, c1: c, c2: c };
  else if (el.classList.contains("rh")) q = { r1: r, r2: r, c1: 0, c2: NUM_COLS - 1 };
  else q = { r1: 1, r2: NUM_ROWS, c1: c, c2: c };
  let all = selectedRanges();
  if (dropCells && el.tagName === "TH") {
    const kept = all.filter((a) => kindOfRange(a) !== "cell");
    if (kept.length) all = kept;
    else if (all.length === 1) all = [];
  }
  const same = (a) => a.r1 === q.r1 && a.r2 === q.r2 && a.c1 === q.c1 && a.c2 === q.c2;
  if (all.some(same)) {
    if (all.length === 1) return paintSelection();
    // Picking the same row / column / cell again takes it out of the selection.
    const rest = all.filter((a) => !same(a)),
      main = rest[rest.length - 1];
    selection = { ar: main.r1, ac: main.c1, ...main, k: kindOfRange(main) };
    extraRanges = rest.slice(0, -1);
  } else {
    extraRanges = all;
    selection = { ar: q.r1, ac: q.c1, ...q, k: kindOfRange(q) };
  }
  paintSelection();
}
function selectRange(ar, ac, r2 = ar, c2 = ac, k = "cell") {
  extraRanges = [];
  selection = {
    ar,
    ac,
    r1: Math.min(ar, r2),
    r2: Math.max(ar, r2),
    c1: Math.min(ac, c2),
    c2: Math.max(ac, c2),
    k,
  };
  paintSelection();
}
function extendSelection(r, c) {
  const s = selection;
  selectRange(s.ar, s.ac, r, c, s.k);
}
function scrollCellIntoView(r, c) {
  const td = cellElements[r][c];
  if (td)
    td.scrollIntoView({
      block: "nearest",
      inline: "nearest",
    });
}
function moveSelection(r, c, ext) {
  r = Math.max(1, Math.min(NUM_ROWS, r));
  c = Math.max(0, Math.min(NUM_COLS - 1, c));
  if (ext) {
    // Shift+Arrow keeps a whole-row / whole-column selection a whole-row / whole-column selection.
    const s = selection;
    if (s.k === "row") selectRange(s.ar, 0, r, NUM_COLS - 1, "row");
    else if (s.k === "col") selectRange(1, s.ac, NUM_ROWS, c, "col");
    else selectRange(s.ar, s.ac, r, c);
  } else selectRange(r, c);
  scrollCellIntoView(r, c);
}
const ext0 = () => {
  const s = selection;
  return {
    r: s.ar === s.r1 ? s.r2 : s.r1,
    c: s.ac === s.c1 ? s.c2 : s.c1,
  };
};
function jumpToEdge(dr, dc, r, c) {
  const e = (r, c) => rawValue(r, c) === "",
    ib = (r, c) => r >= 1 && r <= NUM_ROWS && c >= 0 && c < NUM_COLS;
  let nr = r + dr,
    nc = c + dc;
  if (!ib(nr, nc)) return [r, c];
  if (!e(r, c) && !e(nr, nc)) {
    while (ib(nr + dr, nc + dc) && !e(nr + dr, nc + dc)) {
      nr += dr;
      nc += dc;
    }
  } else {
    while (ib(nr, nc) && e(nr, nc)) {
      nr += dr;
      nc += dc;
    }
    if (!ib(nr, nc)) {
      nr -= dr;
      nc -= dc;
    }
  }
  return [nr, nc];
}
/* editing */

function startEdit(init, keep) {
  const { ar: r, ac: c } = selection;
  editCell = {
    r,
    c,
  };
  isEditing = true;
  const td = cellElements[r][c];
  cellEditor.hidden = false;
  cellEditor.style.cssText = `left:${td.offsetLeft}px;top:${td.offsetTop}px;width:${Math.max(td.offsetWidth, 140)}px;height:${td.offsetHeight}px`;
  cellEditor.value = init === undefined ? rawValue(r, c) : init;
  cellEditor.focus();
  if (keep) cellEditor.setSelectionRange(cellEditor.value.length, cellEditor.value.length);
  else if (init === undefined) cellEditor.setSelectionRange(cellEditor.value.length, cellEditor.value.length);
  formulaInput.value = cellEditor.value;
  if (matchMedia("(max-width:760px)").matches) setTimeout(() => scrollCellIntoView(r, c), 250);
}
function commitEdit(dr, dc) {
  if (!isEditing) return;
  isEditing = false;
  const v = cellEditor.value;
  cellEditor.hidden = true;
  hideAutocomplete();
  highlightFormulaRefs(1);
  if (setCellValue(editCell.r, editCell.c, v)) {
    renderGrid();
    saveWorkbook();
  }
  if (dr || dc) moveSelection(selection.ar + dr, selection.ac + dc);
  gridScroller.focus({
    preventScroll: true,
  });
}
function cancelEdit() {
  isEditing = false;
  cellEditor.hidden = true;
  hideAutocomplete();
  highlightFormulaRefs(1);
  syncFormulaBar();
  gridScroller.focus({
    preventScroll: true,
  });
}
cellEditor.addEventListener("input", () => {
  formulaInput.value = cellEditor.value;
  updateAutocomplete(cellEditor);
  highlightFormulaRefs();
});
cellEditor.addEventListener("blur", () => {
  if (isEditing) commitEdit(0, 0);
});
cellEditor.addEventListener("keydown", (e) => {
  if (acKey(e)) return e.stopPropagation();
  if (e.key === "Enter") {
    e.preventDefault();
    commitEdit(e.shiftKey ? -1 : 1, 0);
  } else if (e.key === "Tab") {
    e.preventDefault();
    commitEdit(0, e.shiftKey ? -1 : 1);
  } else if (e.key === "Escape") {
    e.preventDefault();
    cancelEdit();
  }
  e.stopPropagation();
});
formulaInput.addEventListener("keydown", (e) => {
  if (acKey(e)) return e.stopPropagation();
  if (e.key === "Enter") {
    e.preventDefault();
    formulaInput.blur();
    moveSelection(selection.ar + 1, selection.ac);
  } else if (e.key === "Escape") {
    formulaInput.value = rawValue(selection.ar, selection.ac);
    formulaInput.blur();
  }
  e.stopPropagation();
});
formulaInput.addEventListener("change", () => {
  if (setCellValue(selection.ar, selection.ac, formulaInput.value)) {
    renderGrid();
    saveWorkbook();
  }
});
nameBox.addEventListener("keydown", (e) => {
  if (e.key === "Enter") {
    const nn = workbook.names && workbook.names[nameBox.value.trim().toUpperCase()],
      qq = nn && parseRange(nn.ref);
    if (qq) {
      const si = workbook.sheets.findIndex((x) => x.name === nn.sh);
      if (si !== activeSheetIndex) switchSheet(si);
      selectRange(qq.r1, qq.c1, qq.r2, qq.c2);
      scrollCellIntoView(qq.r1, qq.c1);
      gridScroller.focus();
      e.stopPropagation();
      return;
    }
    const m = /^([A-Z]{1,2})(\d+)(?::([A-Z]{1,2})(\d+))?$/i.exec(nameBox.value.trim());
    if (m) {
      const c = colIndex(m[1]),
        r = +m[2];
      if (c < NUM_COLS && r >= 1 && r <= NUM_ROWS) {
        m[3]
          ? selectRange(r, c, Math.min(NUM_ROWS, +m[4]), Math.min(NUM_COLS - 1, colIndex(m[3])))
          : selectRange(r, c);
        scrollCellIntoView(r, c);
      }
    }
    gridScroller.focus();
  }
  e.stopPropagation();
});
/* structure: insert / delete rows & columns (Excel-style reference adjustment) */

function deleteRowsOrColumns(axis) {
  const spans = axis === "r" ? rowSpans() : colSpans(),
    total = countSpans(spans),
    keepRow = selection.ar,
    keepCol = selection.ac;
  pushUndo();
  // Delete from the bottom / right first, so the spans above and to the left keep their positions.
  for (const [from, to] of [...spans].reverse())
    applyStructureChange(axis, axis === "r" ? from : from + 1, -(to - from + 1));
  const first = spans[0][0];
  if (axis === "r") {
    const r = Math.min(first, NUM_ROWS);
    selectRange(r, keepCol, r, keepCol, "cell");
  } else {
    const c = Math.min(first, NUM_COLS - 1);
    selectRange(keepRow, c, keepRow, c, "cell");
  }
  renderGrid();
  saveWorkbook();
  showToast(`Deleted ${total} ${axis === "r" ? "row" : "column"}${total > 1 ? "s" : ""}`, "Undo", undo);
}
function insertRowsOrColumns(axis, after) {
  const s = selection,
    k = axis === "r" ? s.r2 - s.r1 + 1 : s.c2 - s.c1 + 1,
    at = axis === "r" ? (after ? s.r2 + 1 : s.r1) : after ? s.c2 + 2 : s.c1 + 1;
  pushUndo();
  applyStructureChange(axis, at, k);
  renderGrid();
  saveWorkbook();
  showToast(`Inserted ${k} ${axis === "r" ? "row" : "column"}${k > 1 ? "s" : ""}`, "Undo", undo);
}
/* clipboard */
function selectionRect() {
  const s = selection;
  return {
    r1: s.r1,
    r2: s.r2,
    c1: s.c1,
    c2: s.c2,
  };
}
function copySelection(cut) {
  const b = selectionRect(),
    rows = [];
  for (let r = b.r1; r <= b.r2; r++) {
    const w = [];
    for (let c = b.c1; c <= b.c2; c++) w.push([rawValue(r, c), activeSheet().f[cellAddress(r, c)]]);
  }
  const rr = [];
  for (let r = b.r1; r <= b.r2; r++) {
    const w = [];
    for (let c = b.c1; c <= b.c2; c++)
      w.push([
        rawValue(r, c),
        activeSheet().f[cellAddress(r, c)]
          ? {
              ...activeSheet().f[cellAddress(r, c)],
            }
          : null,
      ]);
    rr.push(w);
  }
  const txt = rr
    .map((w, i) => w.map((_, j) => displayText(cellAddress(b.r1 + i, b.c1 + j))[0]).join("\t"))
    .join("\n");
  copiedCells = {
    rows: rr,
    r0: b.r1,
    c0: b.c1,
    txt,
  };
  try {
    navigator.clipboard && navigator.clipboard.writeText(txt).catch(() => {});
  } catch (e) {}
  if (cut) {
    pushUndo();
    for (let r = b.r1; r <= b.r2; r++)
      for (let c = b.c1; c <= b.c2; c++) delete activeSheet().d[cellAddress(r, c)];
    renderGrid();
    saveWorkbook();
  }
  showToast(cut ? "Cut" : "Copied");
}
function pasteCells(rows, fromR, fromC, tsv) {
  const r0 = selection.r1,
    c0 = selection.c1;
  pushUndo();
  let mr = r0,
    mc = c0;
  rows.forEach((w, i) =>
    w.forEach((cell, j) => {
      const r = r0 + i,
        c = c0 + j;
      if (r > NUM_ROWS || c >= NUM_COLS) return;
      const k = cellAddress(r, c);
      let v = tsv ? cell : cell[0];
      if (!tsv && v[0] === "=") v = shiftRelativeRefs(v, r - (fromR + i), c - (fromC + j));
      if (v === "") delete activeSheet().d[k];
      else activeSheet().d[k] = v;
      if (!tsv) {
        if (cell[1])
          activeSheet().f[k] = {
            ...cell[1],
          };
        else delete activeSheet().f[k];
      }
      mr = Math.max(mr, r);
      mc = Math.max(mc, c);
    }),
  );
  selectRange(r0, c0, mr, mc);
  renderGrid();
  saveWorkbook();
}
function pasteFromClipboard() {
  if (copiedCells) pasteCells(copiedCells.rows, copiedCells.r0, copiedCells.c0, false);
  else if (navigator.clipboard && navigator.clipboard.readText)
    navigator.clipboard
      .readText()
      .then(
        (t) =>
          t &&
          pasteCells(
            t.split(/\r?\n/).map((l) => l.split("\t")),
            0,
            0,
            true,
          ),
      )
      .catch(() => showToast("Paste: allow clipboard access or copy inside the sheet first"));
}
document.addEventListener("copy", (e) => {
  if (isEditing || document.activeElement.tagName === "INPUT") return;
  e.preventDefault();
  copySelection(false);
  e.clipboardData.setData("text/plain", copiedCells.txt);
});
document.addEventListener("cut", (e) => {
  if (isEditing || document.activeElement.tagName === "INPUT") return;
  e.preventDefault();
  copySelection(true);
  e.clipboardData.setData("text/plain", copiedCells.txt);
});
document.addEventListener("paste", (e) => {
  if (isEditing || document.activeElement.tagName === "INPUT") return;
  e.preventDefault();
  const t = e.clipboardData.getData("text/plain");
  if (copiedCells && (t === copiedCells.txt || !t))
    pasteCells(copiedCells.rows, copiedCells.r0, copiedCells.c0, false);
  else if (t)
    pasteCells(
      t
        .replace(/\r?\n$/, "")
        .split(/\r?\n/)
        .map((l) => l.split("\t")),
      0,
      0,
      true,
    );
});
function clearSelection() {
  pushUndo();
  for (const b of selectedRanges())
    for (let r = b.r1; r <= b.r2; r++)
      for (let c = b.c1; c <= b.c2; c++) delete activeSheet().d[cellAddress(r, c)];
  renderGrid();
  saveWorkbook();
}
/* formatting */
function applyFormat(fn) {
  pushUndo();
  for (const b of selectedRanges())
    for (let r = b.r1; r <= b.r2; r++)
      for (let c = b.c1; c <= b.c2; c++) fn(formatFor(cellAddress(r, c)), cellAddress(r, c));
  renderGrid();
  saveWorkbook();
}
const toggleFormat = (p) => {
  const on = !(activeSheet().f[cellAddress(selection.ar, selection.ac)] || {})[p];
  applyFormat((o) => {
    if (on) o[p] = 1;
    else delete o[p];
  });
};
const decimalsOf = (k) => {
  const s = displayText(k)[0];
  return (s.split(".")[1] || "").replace(/\D/g, "").length;
};
function insertAutoSum() {
  const s = selection;
  pushUndo();
  if (s.r1 === s.r2 && s.c1 === s.c2) {
    let r = s.ar - 1;
    while (
      r >= 1 &&
      typeof (() => {
        try {
          return cellValue(activeSheet(), cellAddress(r, s.ac));
        } catch (e) {
          return "";
        }
      })() === "number"
    )
      r--;
    if (r === s.ar - 1) return;
    activeSheet().d[cellAddress(s.ar, s.ac)] =
      `=SUM(${cellAddress(r + 1, s.ac)}:${cellAddress(s.ar - 1, s.ac)})`;
  } else
    for (let c = s.c1; c <= s.c2; c++)
      activeSheet().d[cellAddress(s.r2 + 1, c)] = `=SUM(${cellAddress(s.r1, c)}:${cellAddress(s.r2, c)})`;
  renderGrid();
  saveWorkbook();
}
/* dialogs */
function openDialog(title, html, onok, okt) {
  closeDialog();
  const d = document.createElement("div");
  d.id = "dl";
  d.innerHTML = `<div class="box" role="dialog" aria-label="${title}"><h3>${title}</h3><div id="db">${html}</div><div class="row">${onok ? `<button class="p" id="dok">${okt || "OK"}</button>` : ""}<button id="dno">Close</button></div></div>`;
  document.body.appendChild(d);
  d.onclick = (e) => {
    if (e.target === d) closeDialog();
  };
  qs("#dno").onclick = closeDialog;
  if (onok)
    qs("#dok").onclick = () => {
      if (onok() !== false) closeDialog();
    };
  const i = d.querySelector("input");
  if (i) i.focus();
  return d;
}
const closeDialog = () => {
  const d = qs("#dl");
  if (d) d.remove();
};
const SHORTCUTS = [
  ["Ctrl + C / X / V", "Copy / Cut / Paste"],
  ["Ctrl + Z", "Undo"],
  ["Ctrl + Y  or  Ctrl + Shift + Z", "Redo"],
  ["Ctrl + A", "Select all"],
  ["Ctrl + S", "Save workbook"],
  ["Ctrl + F", "Find"],
  ["Ctrl + H", "Find and replace"],
  ["Ctrl + B / I / U", "Bold / Italic / Underline"],
  ["Delete", "Clear selected cell contents"],
  ["F2", "Edit selected cell"],
  ["Enter / Shift + Enter", "Confirm entry and move down / up"],
  ["Tab / Shift + Tab", "Move right / left (confirms entry)"],
  ["Esc", "Cancel editing"],
  ["Arrow keys", "Move between cells"],
  ["Shift + Arrow keys", "Extend selection"],
  ["Ctrl + Arrow keys", "Jump to the edge of data"],
  ["Ctrl + Shift + Arrow keys", "Select to the edge of data"],
  ["Home / Ctrl + Home", "Start of row / cell A1"],
  ["Ctrl + Space", "Select entire column"],
  ["Shift + Space", "Select entire row"],
  ["Ctrl + - (minus)", "Delete selected cells' rows / columns (select a row or column first)"],
  ["Ctrl + Shift + + (plus)", "Insert row / column (select a row or column first)"],
  ["Ctrl + Shift + 5 / 4", "Percent / Currency format"],
  ["F1  or  Ctrl + /", "Show this shortcut list"],
  ["Right-click or long-press", "Context menu (cell, row, column)"],
  ["Double-tap / double-click", "Edit a cell"],
  ["Click or tap a row / column header", "Select it; drag or Shift+click for several"],
];
function showShortcutHelp() {
  const d = openDialog(
    "Keyboard shortcuts",
    `<input id="hq" placeholder="Search shortcuts…" aria-label="Search shortcuts"><table id="ht"></table>`,
  );
  const f = () => {
    const q = qs("#hq").value.toLowerCase();
    qs("#ht").innerHTML =
      SHORTCUTS.filter((x) => (x[0] + x[1]).toLowerCase().includes(q))
        .map((x) => `<tr><td><kbd>${x[0].replace(/</g, "&lt;")}</kbd></td><td>${x[1]}</td></tr>`)
        .join("") || "<tr><td>No match</td></tr>";
  };
  qs("#hq").oninput = f;
  f();
}
function openFindDialog(rep) {
  const d = openDialog(
    rep ? "Find and replace" : "Find",
    `<input id="ff" placeholder="Find what"><input id="fr" placeholder="Replace with" ${rep ? "" : "hidden"}><p id="fs" style="color:var(--mut)"></p>`,
    null,
  );
  const row = d.querySelector(".row");
  const n = document.createElement("button");
  n.textContent = "Find next";
  n.onclick = findNext;
  row.prepend(n);
  if (rep) {
    const a = document.createElement("button");
    a.className = "p";
    a.textContent = "Replace all";
    a.onclick = replaceAll;
    row.prepend(a);
  }
  qs("#ff").addEventListener("keydown", (e) => {
    if (e.key === "Enter") findNext();
  });
}
function findNext() {
  const q = qs("#ff").value.toLowerCase();
  if (!q) return;
  const keys = Object.keys(activeSheet().d)
    .filter(
      (k) => activeSheet().d[k].toLowerCase().includes(q) || displayText(k)[0].toLowerCase().includes(q),
    )
    .sort((a, b) => {
      const [c1, r1] = parseAddress(a),
        [c2, r2] = parseAddress(b);
      return r1 - r2 || c1 - c2;
    });
  if (!keys.length) {
    qs("#fs").textContent = "No matches.";
    return;
  }
  const cp = selection.ar * 100 + selection.ac;
  let k =
    keys.find((k) => {
      const [c, r] = parseAddress(k);
      return r * 100 + c > cp;
    }) || keys[0];
  const [c, r] = parseAddress(k);
  selectRange(r, c);
  scrollCellIntoView(r, c);
  qs("#fs").textContent = `${keys.length} cell(s) match. Showing ${k}.`;
}
function replaceAll() {
  const q = qs("#ff").value;
  if (!q) return;
  const re = new RegExp(q.replace(/[.*+?^${}()|[\]\\]/g, "\\$&"), "gi"),
    rp = qs("#fr").value;
  let n = 0;
  pushUndo();
  for (const k in activeSheet().d)
    if (re.test(activeSheet().d[k])) {
      re.lastIndex = 0;
      activeSheet().d[k] = activeSheet().d[k].replace(re, () => rp);
      n++;
    }
  re.lastIndex = 0;
  calcCache = {};
  renderGrid();
  saveWorkbook();
  qs("#fs").textContent = n + " cell(s) changed.";
}
/* sheets */
function renderSheetTabs() {
  qs("#tabs").innerHTML =
    workbook.sheets
      .map((s, i) => `<button class="${i === activeSheetIndex ? "on" : ""}" data-sh="${i}"></button>`)
      .join("") +
    '<button data-a="newsheet" aria-label="Add sheet">＋</button>' +
    (workbook.sheets.length > 1 ? '<button data-a="delsheet" aria-label="Delete this sheet">🗑</button>' : "");
  qsa("#tabs [data-sh]").forEach((b, i) => (b.textContent = workbook.sheets[i].name));
}
function switchSheet(i) {
  if (isEditing) commitEdit(0, 0);
  activeSheetIndex = i;
  calcCache = {};
  selectRange(1, 0);
  renderSheetTabs();
  applyColumnWidths();
  renderGrid();
  saveWorkbook();
}
function addSheet() {
  pushUndo();
  let n = workbook.sheets.length + 1;
  while (findSheet("Sheet" + n)) n++;
  workbook.sheets.push({
    name: "Sheet" + n,
    d: {},
    f: {},
  });
  switchSheet(workbook.sheets.length - 1);
}
function renameSheet(i) {
  const o = workbook.sheets[i].name,
    n = (prompt("Rename sheet", o) || "").trim().replace(/[!'"]/g, "");
  if (!n || n === o || findSheet(n)) return;
  pushUndo();
  for (const sh of workbook.sheets)
    for (const k in sh.d) if (sh.d[k][0] === "=") sh.d[k] = sh.d[k].split(o + "!").join(n + "!");
  workbook.sheets[i].name = n;
  calcCache = {};
  renderSheetTabs();
  renderGrid();
  saveWorkbook();
}
/* menus */

const closeMenu = () => {
  const m = qs("#cm");
  if (m) m.remove();
};
const pluralize = (n, w) => n + " " + w + (n > 1 ? "s" : "");
function contextMenuItems() {
  const s = selection,
    nr = s.r2 - s.r1 + 1,
    nc = s.c2 - s.c1 + 1,
    base = [["Cut", "cut", "Ctrl+X"], ["Copy", "copy", "Ctrl+C"], ["Paste", "paste", "Ctrl+V"], "-"];
  const ir = [
      ["Insert " + pluralize(nr, "row") + " above", "insra"],
      ["Insert " + pluralize(nr, "row") + " below", "insrb"],
    ],
    ic = [
      ["Insert " + pluralize(nc, "column") + " left", "inscl"],
      ["Insert " + pluralize(nc, "column") + " right", "inscr"],
    ],
    dr = ["Delete " + pluralize(countSpans(rowSpans()), "row"), "delr", "Ctrl+-"],
    dc = ["Delete " + pluralize(countSpans(colSpans()), "column"), "delc", "Ctrl+-"];
  if (s.k === "row") return [...base, ...ir, dr, "-", ["Clear contents", "clear", "Del"]];
  if (s.k === "col") return [...base, ...ic, dc, "-", ["Clear contents", "clear", "Del"]];
  return [...base, ...ir, ...ic, "-", dr, dc, "-", ["Clear contents", "clear", "Del"]];
}
/* actions */
const actions = {
  undo,
  redo,
  cut: () => copySelection(true),
  copy: () => copySelection(false),
  paste: pasteFromClipboard,
  clear: clearSelection,
  delr: () => deleteRowsOrColumns("r"),
  delc: () => deleteRowsOrColumns("c"),
  insra: () => insertRowsOrColumns("r", 0),
  insrb: () => insertRowsOrColumns("r", 1),
  inscl: () => insertRowsOrColumns("c", 0),
  inscr: () => insertRowsOrColumns("c", 1),
  insr: () => insertRowsOrColumns("r", 0),
  insc: () => insertRowsOrColumns("c", 0),
  b: () => toggleFormat("b"),
  i: () => toggleFormat("i"),
  u: () => toggleFormat("u"),
  cur: () =>
    applyFormat((o) => {
      o.n = o.n === "cur" ? "" : "cur";
    }),
  pct: () =>
    applyFormat((o) => {
      o.n = o.n === "pct" ? "" : "pct";
    }),
  "dec+": () =>
    applyFormat((o, k) => {
      o.dp = Math.min(8, (o.dp ?? decimalsOf(k)) + 1);
    }),
  "dec-": () =>
    applyFormat((o, k) => {
      o.dp = Math.max(0, (o.dp ?? decimalsOf(k)) - 1);
    }),
  sum: insertAutoSum,
  find: () => openFindDialog(0),
  repl: () => openFindDialog(1),
  help: showShortcutHelp,
  save: () => {
    saveWorkbook(1);
    showToast("Workbook saved in this browser");
  },
  newsheet: addSheet,
  delsheet: () => {
    if (workbook.sheets.length < 2) return;
    if (!confirm("Delete sheet “" + activeSheet().name + "”?")) return;
    pushUndo();
    const n = activeSheet().name;
    workbook.sheets.splice(activeSheetIndex, 1);
    activeSheetIndex = Math.max(0, activeSheetIndex - 1);
    for (const sh of workbook.sheets)
      for (const k in sh.d) if (sh.d[k][0] === "=") sh.d[k] = sh.d[k].split(n + "!").join("#REF!");
    switchSheet(activeSheetIndex);
  },
  grid: () => gridTable.classList.toggle("ng"),
  reset: () => {
    if (confirm("Replace the workbook with the sample data?")) {
      pushUndo();
      workbook = createSampleWorkbook();
      activeSheetIndex = 0;
      calcCache = {};
      renderSheetTabs();
      selectRange(1, 0);
      renderGrid();
      saveWorkbook();
    }
  },
  theme: () => {
    const d = document.documentElement,
      dk = d.dataset.theme ? d.dataset.theme === "dark" : matchMedia("(prefers-color-scheme:dark)").matches;
    d.dataset.theme = dk ? "light" : "dark";
    try {
      localStorage.setItem("lw-theme", d.dataset.theme);
    } catch (e) {}
  },
  "m-ins": () => {
    const b = qs("#mbar").getBoundingClientRect();
    openMenu(
      contextMenuItems().filter((x) => x === "-" || /^ins/.test(x[1])),
      0,
      b.top,
    );
  },
  "m-del": () => {
    const b = qs("#mbar").getBoundingClientRect();
    openMenu(
      contextMenuItems()
        .filter((x) => x === "-" || /^del|clear/.test(x[1]))
        .filter((x, i, a) => !(x === "-" && (i === 0 || a[i - 1] === "-"))),
      0,
      b.top,
    );
  },
  "m-more": () => {
    const b = qs("#mbar").getBoundingClientRect();
    openMenu(
      [
        ["Select mode (drag to select)", "selmode"],
        ["Insert function ƒx", "fx"],
        ["Employee data", "ds-emp"],
        ["HR data (20 rows)", "ds-hr"],
        ["Sales data", "ds-sales"],
        ["Italic", "i"],
        ["Underline", "u"],
        ["Currency ₹", "cur"],
        ["Percent %", "pct"],
        ["AutoSum", "sum"],
        ["Sort A→Z", "sort"],
        ["Find", "find"],
        ["Find and replace", "repl"],
        ["Select all", "all"],
        ["Keyboard shortcuts", "help"],
        ["Toggle gridlines", "grid"],
        ["Theme", "theme"],
      ],
      0,
      b.top,
    );
  },
  all: () => selectRange(1, 0, NUM_ROWS, NUM_COLS - 1, "all"),
};
for (const a of ["left", "center", "right"])
  actions["al-" + a] = () =>
    applyFormat((o) => {
      if (o.al === a) delete o.al;
      else o.al = a;
    });
document.addEventListener("click", (e) => {
  const b = e.target.closest("[data-a]");
  const was = qs("#cm");
  // The tap that ends a long-press must not close the menu it just opened.
  if (was && !was.contains(e.target) && !(b && was.contains(b)) && Date.now() - menuOpenedAt > 500) closeMenu();
  if (b) {
    const a = b.dataset.a;
    if (was && was.contains(b)) closeMenu();
    if (actions[a]) actions[a]();
    if (!(a === "help" || a === "find" || a === "repl"))
      gridScroller.focus({
        preventScroll: true,
      });
  }
  const t = e.target.closest("[data-sh]");
  if (t) switchSheet(+t.dataset.sh);
  const rt = e.target.closest("[data-rt]");
  if (rt) {
    qsa("[data-rt]").forEach((x) => x.classList.toggle("on", x === rt));
    qsa(".rp").forEach((x) => x.classList.toggle("on", x.id === "rp-" + rt.dataset.rt));
  }
});
document.addEventListener("dblclick", (e) => {
  const t = e.target.closest("[data-sh]");
  if (t) renameSheet(+t.dataset.sh);
});
qs("#bgc").addEventListener("input", (e) =>
  applyFormat((o) => {
    o.bg = e.target.value;
  }),
);
qs("#tcc").addEventListener("input", (e) =>
  applyFormat((o) => {
    o.c = e.target.value;
  }),
);
/* pointer: mouse drag-select, touch tap / double-tap / long-press (scrolling stays native) */
const gridTargetOf = (e) => e.target.closest("td[data-r],th[data-r],th[data-c],th[data-all]");
function selectFromPointer(el, shift) {
  if (el.dataset.all !== undefined) return actions.all();
  const r = +el.dataset.r,
    c = el.dataset.c !== undefined ? +el.dataset.c : null;
  if (el.tagName === "TD") {
    if (shift) extendSelection(r, c);
    else selectRange(r, c);
    return;
  }
  if (el.classList.contains("rh")) {
    if (shift && selection.k === "row") selectRange(selection.ar, 0, r, NUM_COLS - 1, "row");
    else selectRange(r, 0, r, NUM_COLS - 1, "row");
  } else {
    if (shift && selection.k === "col") selectRange(1, selection.ac, NUM_ROWS, c, "col");
    else selectRange(1, c, NUM_ROWS, c, "col");
  }
}
function openContextMenuAt(x, y) {
  openMenu(contextMenuItems(), x, y);
}
let pd = null;
gridScroller.addEventListener("pointerdown", (e) => {
  if (e.target === cellEditor) return;
  const el = gridTargetOf(e);
  if (!el) return;
  closeMenu();
  if (el.tagName === "TD") {
    const r = +el.dataset.r,
      c = +el.dataset.c,
      f = activeSheet().f[cellAddress(r, c)],
      cl = el.classList,
      rt = e.clientX > el.getBoundingClientRect().right - 24;
    if (cl.contains("fbtn") && rt) {
      e.preventDefault();
      if (isEditing) commitEdit(0, 0);
      selectRange(r, c);
      openFilterDialog(c);
      return;
    }
    if (cl.contains("ddc") && rt) {
      e.preventDefault();
      if (isEditing) commitEdit(0, 0);
      selectRange(r, c);
      openDropdownList(el);
      return;
    }
    if (f && f.cb && !e.shiftKey) {
      e.preventDefault();
      if (isEditing) commitEdit(0, 0);
      selectRange(r, c);
      if (setCellValue(r, c, rawValue(r, c).toUpperCase() === "TRUE" ? "FALSE" : "TRUE")) {
        renderGrid();
        saveWorkbook();
      }
      return;
    }
  }
  if (isEditing && canPointCells() && el.tagName === "TD") {
    e.preventDefault();
    startPointing(+el.dataset.r, +el.dataset.c);
    dragState = {
      kind: "p",
    };
    return;
  }
  if (isEditing) commitEdit(0, 0);
  if (
    e.pointerType === "mouse" &&
    el.classList.contains("ch") &&
    e.clientX > el.getBoundingClientRect().right - 8
  ) {
    e.preventDefault();
    columnResize = {
      c: +el.dataset.c,
      x: e.clientX,
      w: el.offsetWidth,
    };
    return;
  }
  if (
    e.pointerType === "mouse" &&
    el.classList.contains("rh") &&
    e.clientY > el.getBoundingClientRect().bottom - 6
  ) {
    e.preventDefault();
    rowResize = {
      r: +el.dataset.r,
      y: e.clientY,
      h: el.offsetHeight,
    };
    return;
  }
  if (e.pointerType === "touch") {
    pd = {
      el,
      x: e.clientX,
      y: e.clientY,
      t: Date.now(),
      moved: false,
    };
    clearTimeout(longPressTimer);
    longPressTimer = setTimeout(() => {
      if (pd && !pd.moved) {
        pd.lp = true;
        const inSel =
          el.tagName === "TD" &&
          +el.dataset.r >= selection.r1 &&
          +el.dataset.r <= selection.r2 &&
          +el.dataset.c >= selection.c1 &&
          +el.dataset.c <= selection.c2;
        if (!inSel && !(selectMode && el.tagName === "TH")) selectFromPointer(el, false);
        navigator.vibrate && navigator.vibrate(15);
        openContextMenuAt(pd.x, pd.y);
      }
    }, 480);
    if (el.tagName === "TH" || selectMode) {
      // Touch on a row number / column letter (or any cell in Select mode): select now and keep extending while dragging.
      // In Select mode every row number / column letter you touch is ADDED to the selection; touch it again to remove it.
      const addMode = selectMode && el.tagName === "TH";
      if (addMode) addToSelection(el, true);
      else selectFromPointer(el, false);
      dragState = {
        kind: el.tagName === "TD" ? "c" : el.classList.contains("rh") ? "r" : el.dataset.c !== undefined ? "k" : null,
        multi: addMode,
      };
      lastPointer = { x: e.clientX, y: e.clientY };
      startAutoScroll();
    }
    return;
  }
  if (e.button !== 0) return;
  e.preventDefault();
  gridScroller.focus({
    preventScroll: true,
  });
  // Ctrl/Cmd+click adds another row, column or cell range; Shift+click extends the current one.
  const multi = (e.ctrlKey || e.metaKey) && el.dataset.all === undefined;
  if (multi) addToSelection(el);
  else selectFromPointer(el, e.shiftKey);
  dragState = {
    kind:
      el.tagName === "TD" ? "c" : el.classList.contains("rh") ? "r" : el.dataset.c !== undefined ? "k" : null,
    multi,
  };  lastPointer = { x: e.clientX, y: e.clientY };
  startAutoScroll();
});
addEventListener("pointermove", (e) => {
  if (pd && (Math.abs(e.clientX - pd.x) > 8 || Math.abs(e.clientY - pd.y) > 8)) {
    pd.moved = true;
    clearTimeout(longPressTimer);
  }
  if (!dragState || !dragState.kind) return;
  lastPointer = { x: e.clientX, y: e.clientY };
  dragSelectTo(e.clientX, e.clientY);
});
/* Extend the selection to whatever cell / header is under the finger or mouse. */
function dragSelectTo(x, y) {
  const el = document.elementFromPoint(x, y),
    t = el && el.closest && el.closest("td[data-r],th[data-r],th[data-c]");
  if (!t || !dragState) return;
  const r = +t.dataset.r,
    c = +t.dataset.c,
    keep = dragState.multi ? extraRanges : null; // ranges picked earlier with Ctrl / in Select mode
  if (dragState.kind === "p") {
    if (t.tagName === "TD") updatePointing(r, c);
    return;
  }
  if (dragState.kind === "c" && t.tagName === "TD") extendSelection(r, c);
  else if (dragState.kind === "r" && t.classList.contains("rh")) selectRange(selection.ar, 0, r, NUM_COLS - 1, "row");
  else if (dragState.kind === "k" && t.dataset.c !== undefined && t.tagName === "TH")
    selectRange(1, selection.ac, NUM_ROWS, c, "col");
  if (keep) {
    extraRanges = keep;
    paintSelection();
  }
}
/* Select mode (touch): dragging selects cells instead of scrolling the sheet. */
let selectMode = false,
  lastPointer = null,
  autoScrollFrame = 0;
actions.selmode = () => {
  selectMode = !selectMode;
  gridScroller.classList.toggle("selmode", selectMode);
  qs("#selbtn").classList.toggle("on", selectMode);
  showToast(
    selectMode
      ? "Select mode ON: drag over cells; tap row numbers or column letters to add several (tap again to remove). Tap ☑ again to scroll."
      : "Select mode off: dragging scrolls the sheet.",
  );
};
/* While dragging a selection near an edge, scroll the sheet so the range can grow beyond the screen. */
function startAutoScroll() {
  if (!autoScrollFrame) autoScrollFrame = requestAnimationFrame(autoScrollTick);
}
function autoScrollTick() {
  autoScrollFrame = 0;
  if (!dragState || !dragState.kind || !lastPointer) return;
  const box = gridScroller.getBoundingClientRect(),
    edge = 44,
    head = 56;
  let dx = 0,
    dy = 0;
  if (dragState.kind !== "k") dy = lastPointer.y > box.bottom - edge ? 14 : lastPointer.y < box.top + head ? -14 : 0;
  if (dragState.kind !== "r") dx = lastPointer.x > box.right - edge ? 14 : lastPointer.x < box.left + head + 10 ? -14 : 0;
  if (dx || dy) {
    gridScroller.scrollLeft += dx;
    gridScroller.scrollTop += dy;
    dragSelectTo(lastPointer.x, lastPointer.y);
  }
  autoScrollFrame = requestAnimationFrame(autoScrollTick);
}
addEventListener("pointerup", (e) => {
  dragState = null;
  clearTimeout(longPressTimer);
  if (pointState) {
    pointState = null;
    if (isEditing) cellEditor.focus();
  }
  if (!pd) return;
  const p = pd;
  pd = null;
  if (p.lp || p.moved) return;
  const now = Date.now();
  // Headers (and every touch in Select mode) were already handled on touch-down.
  if (!(p.el.tagName === "TH" || selectMode)) selectFromPointer(p.el, false);
  if (p.el.tagName === "TD") {
    if (now - lastTapTime < 350 && selection.ar === +p.el.dataset.r && selection.ac === +p.el.dataset.c) {
      startEdit();
      lastTapTime = 0;
    } else lastTapTime = now;
  }
});
addEventListener("pointercancel", () => {
  pd = null;
  dragState = null;
  clearTimeout(longPressTimer);
});
gridScroller.addEventListener("dblclick", (e) => {
  const el = gridTargetOf(e);
  if (el && el.tagName === "TD" && e.pointerType !== "touch") {
    selectFromPointer(el, false);
    startEdit();
  }
});
gridScroller.addEventListener("contextmenu", (e) => {
  e.preventDefault();
  if (e.pointerType === "touch" || pd) return;
  const el = gridTargetOf(e);
  if (!el) return;
  const inSel =
    el.tagName === "TD" &&
    +el.dataset.r >= selection.r1 &&
    +el.dataset.r <= selection.r2 &&
    +el.dataset.c >= selection.c1 &&
    +el.dataset.c <= selection.c2;
  if (!inSel) selectFromPointer(el, false);
  openContextMenuAt(e.clientX, e.clientY);
});
/* keyboard */
document.addEventListener("keydown", (e) => {
  if (e.defaultPrevented) return;
  const k = e.key,
    m = e.ctrlKey || e.metaKey,
    lk = k.toLowerCase(),
    tgt0 = document.activeElement && document.activeElement.tagName;
  if (k === "Escape") {
    closeMenu();
    closeDialog();
    return;
  }
  if (k === "F1" || (m && k === "/")) {
    e.preventDefault();
    showShortcutHelp();
    return;
  }
  if (qs("#dl") || tgt0 === "INPUT" || tgt0 === "SELECT" || tgt0 === "TEXTAREA") return;
  if (m && !e.shiftKey && "zysfhbiua".includes(lk) && lk.length === 1) {
    e.preventDefault();
    ({
      z: undo,
      y: redo,
      s: actions.save,
      f: actions.find,
      h: actions.repl,
      b: actions.b,
      i: actions.i,
      u: actions.u,
      a: actions.all,
    })[lk]();
    return;
  }
  if (m && e.shiftKey && lk === "z") {
    e.preventDefault();
    redo();
    return;
  }
  if (m && e.shiftKey && (k === "5" || k === "%")) {
    e.preventDefault();
    actions.pct();
    return;
  }
  if (m && e.shiftKey && (k === "4" || k === "$")) {
    e.preventDefault();
    actions.cur();
    return;
  }
  if (m && (k === "-" || k === "_")) {
    e.preventDefault();
    const s = selection.k;
    if (s === "row") deleteRowsOrColumns("r");
    else if (s === "col") deleteRowsOrColumns("c");
    else showToast("Select a whole row or column first (Shift+Space / Ctrl+Space)");
    return;
  }
  if (m && (k === "+" || k === "=") && (e.shiftKey || k === "+")) {
    e.preventDefault();
    if (selection.k === "col") insertRowsOrColumns("c", 0);
    else if (selection.k === "row") insertRowsOrColumns("r", 0);
    else showToast("Select a whole row or column first (Shift+Space / Ctrl+Space)");
    return;
  }
  if (m && k === " ") {
    e.preventDefault();
    selectRange(1, selection.ac, NUM_ROWS, selection.c2, "col");
    selection.c1 = Math.min(selection.ac, selection.c2);
    paintSelection();
    return;
  }
  if (!m && e.shiftKey && k === " ") {
    e.preventDefault();
    selectRange(selection.ar, 0, selection.r2, NUM_COLS - 1, "row");
    return;
  }
  const D = {
    ArrowUp: [-1, 0],
    ArrowDown: [1, 0],
    ArrowLeft: [0, -1],
    ArrowRight: [0, 1],
  }[k];
  if (D) {
    e.preventDefault();
    const x = ext0();
    if (e.shiftKey) {
      const [r, c] = m ? jumpToEdge(D[0], D[1], x.r, x.c) : [x.r + D[0], x.c + D[1]];
      moveSelection(r, c, true);
    } else {
      const [r, c] = m
        ? jumpToEdge(D[0], D[1], selection.ar, selection.ac)
        : [selection.ar + D[0], selection.ac + D[1]];
      moveSelection(r, c);
    }
    return;
  }
  if (k === "Tab") {
    e.preventDefault();
    moveSelection(selection.ar, selection.ac + (e.shiftKey ? -1 : 1));
    return;
  }
  if (k === "Enter") {
    e.preventDefault();
    if (selection.r1 !== selection.r2 || selection.c1 !== selection.c2) {
      /* move inside selection */
    }
    moveSelection(selection.ar + (e.shiftKey ? -1 : 1), selection.ac);
    return;
  }
  if (k === "F2") {
    e.preventDefault();
    startEdit(undefined, true);
    return;
  }
  if (k === "Delete") {
    e.preventDefault();
    clearSelection();
    return;
  }
  if (k === "Backspace") {
    e.preventDefault();
    startEdit("");
    return;
  }
  if (k === "Home") {
    e.preventDefault();
    m ? moveSelection(1, 0) : moveSelection(selection.ar, 0);
    return;
  }
  if (k === "End" && m) {
    e.preventDefault();
    let r = 1,
      c = 0;
    for (const x in activeSheet().d) {
      const [cc, rr] = parseAddress(x);
      r = Math.max(r, rr);
      c = Math.max(c, cc);
    }
    moveSelection(r, c);
    return;
  }
  if (k === "PageDown" || k === "PageUp") {
    e.preventDefault();
    moveSelection(selection.ar + (k === "PageDown" ? 15 : -15), selection.ac);
    return;
  }
  if (k.length === 1 && !m && !e.altKey) {
    e.preventDefault();
    startEdit(k);
  }
});
