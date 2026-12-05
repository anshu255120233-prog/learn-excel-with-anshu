/**
 * simulator-lab.js
 * Practice-lab features: formula suggestions, click-to-insert references, fill handle, ƒx function list,
 * selection statistics, column resize, sample datasets.
 *
 * Learn Excel with Anshu: Practical Simulator. Load order is set in simulator.html;
 * these are plain scripts that share one global scope.
 */

const FUNCTION_SYNTAX = {
  SUM: "SUM(number1, [number2], …)",
  AVERAGE: "AVERAGE(number1, …)",
  MIN: "MIN(number1, …)",
  MAX: "MAX(number1, …)",
  COUNT: "COUNT(value1, …)",
  COUNTA: "COUNTA(value1, …)",
  IF: "IF(test, value_if_true, [value_if_false])",
  IFERROR: "IFERROR(value, value_if_error)",
  SUMIF: "SUMIF(range, criteria, [sum_range])",
  COUNTIF: "COUNTIF(range, criteria)",
  AVERAGEIF: "AVERAGEIF(range, criteria, [average_range])",
  VLOOKUP: "VLOOKUP(lookup_value, table, col_index, [FALSE])",
  XLOOKUP: "XLOOKUP(lookup_value, lookup_range, return_range, [if_not_found])",
  LEFT: "LEFT(text, [n])",
  RIGHT: "RIGHT(text, [n])",
  MID: "MID(text, start, n)",
  LEN: "LEN(text)",
  UPPER: "UPPER(text)",
  LOWER: "LOWER(text)",
  TRIM: "TRIM(text)",
  CONCAT: "CONCAT(text1, …)",
  ROUND: "ROUND(number, digits)",
  ABS: "ABS(number)",
  AND: "AND(test1, …)",
  OR: "OR(test1, …)",
  NOT: "NOT(test)",
};
const allFunctionNames = () => [...new Set([...Object.keys(FUNCTIONS), "IF", "IFERROR"])].sort();
let acI = 0,
  acL = [],
  pointState = null,
  columnResize = null,
  fillDrag = null,
  lastFill = null;
function hideAutocomplete() {
  const a = qs("#ac");
  if (a) a.remove();
  acL = [];
}
function updateAutocomplete(inp) {
  hideAutocomplete();
  const v = inp.value;
  if (v[0] !== "=" || !autocompleteOn) return;
  const p = inp.selectionStart == null ? v.length : inp.selectionStart,
    pre = v.slice(0, p),
    h = /([A-Za-z]+)\((?:[^()]*)$/.exec(pre);
  if (h && FUNCTION_SYNTAX[h[1].toUpperCase()])
    qs("#st").textContent = "ƒ " + FUNCTION_SYNTAX[h[1].toUpperCase()];
  const m = /(?<![\w.$!'])[A-Za-z]+$/.exec(pre);
  if (!m) return;
  const q = m[0].toUpperCase();
  acL = allFunctionNames()
    .filter((k) => k.startsWith(q) && k !== q)
    .slice(0, 6);
  if (!acL.length) return;
  acI = 0;
  const a = document.createElement("div");
  a.id = "ac";
  a.innerHTML = acL
    .map(
      (k, i) =>
        `<button data-ac="${k}" class="${i ? "" : "on"}"><b>${k}</b><small>${FUNCTION_SYNTAX[k] || ""}</small></button>`,
    )
    .join("");
  document.body.appendChild(a);
  const r = inp.getBoundingClientRect();
  a.style.left = Math.max(4, Math.min(r.left, innerWidth - a.offsetWidth - 4)) + "px";
  a.style.top = Math.max(4, Math.min(r.bottom + 2, innerHeight - a.offsetHeight - 4)) + "px";
}
function applyAutocomplete(k) {
  const inp = isEditing ? cellEditor : formulaInput,
    p = inp.selectionStart,
    v = inp.value,
    m = /[A-Za-z]+$/.exec(v.slice(0, p));
  if (!m) return;
  inp.value = v.slice(0, p - m[0].length) + k + "(" + v.slice(p);
  const q = p - m[0].length + k.length + 1;
  inp.setSelectionRange(q, q);
  hideAutocomplete();
  qs("#st").textContent = "ƒ " + (FUNCTION_SYNTAX[k] || "");
  if (inp === cellEditor) formulaInput.value = cellEditor.value;
  inp.focus();
  highlightFormulaRefs();
}
function acKey(e) {
  if (!acL.length) return false;
  if (e.key === "ArrowDown" || e.key === "ArrowUp") {
    e.preventDefault();
    acI = (acI + (e.key === "ArrowDown" ? 1 : acL.length - 1)) % acL.length;
    qsa("#ac button").forEach((b, i) => b.classList.toggle("on", i === acI));
    return true;
  }
  if (e.key === "Tab") {
    e.preventDefault();
    applyAutocomplete(acL[acI]);
    return true;
  }
  return false;
}
formulaInput.addEventListener("input", () => updateAutocomplete(formulaInput));
formulaInput.addEventListener("blur", () => setTimeout(hideAutocomplete, 150));
document.addEventListener("pointerdown", (e) => {
  if (e.target.closest("#ac")) e.preventDefault();
  const f = qs("#fo");
  if (f && !f.contains(e.target)) {
    f.remove();
    lastFill = null;
  }
});
document.addEventListener("click", (e) => {
  let b = e.target.closest("[data-ac]");
  if (b) applyAutocomplete(b.dataset.ac);
  b = e.target.closest("[data-fx]");
  if (b) {
    closeDialog();
    const c = rawValue(selection.ar, selection.ac);
    startEdit((c[0] === "=" ? c : "=") + b.dataset.fx + "(", true);
  }
  b = e.target.closest("[data-fo]");
  if (b && lastFill) {
    lastFill.old.forEach(([k, v]) => {
      if (v == null) delete activeSheet().d[k];
      else activeSheet().d[k] = v;
    });
    fillCells(lastFill.b, lastFill.dir, lastFill.len, b.dataset.fo);
    renderGrid();
    saveWorkbook();
    qsa("#fo button").forEach((x) => x.classList.toggle("on", x === b));
  }
});
actions.fx = () => {
  openDialog("Insert function", '<input id="fq" placeholder="Search functions…"><div id="fl"></div>');
  const f = () => {
    const q = qs("#fq").value.toUpperCase();
    qs("#fl").innerHTML = allFunctionNames()
      .filter((k) => k.includes(q))
      .map(
        (k) =>
          `<button class="fxi" data-fx="${k}"><b>${k}</b><br><small>${FUNCTION_SYNTAX[k] || ""}</small></button>`,
      )
      .join("");
  };
  qs("#fq").oninput = f;
  f();
};
/* click or drag cells while typing a formula = insert a reference / range, with coloured highlights */
const canPointCells = () =>
  isEditing &&
  cellEditor.value[0] === "=" &&
  /[=(,+\-*\/&<>^]$/.test(cellEditor.value.slice(0, cellEditor.selectionStart));
function startPointing(r, c) {
  const v = cellEditor.value,
    p = cellEditor.selectionStart;
  pointState = {
    pre: v.slice(0, p),
    post: v.slice(p),
    a: [r, c],
  };
  updatePointing(r, c);
}
function updatePointing(r, c) {
  const a = pointState.a,
    t = a[0] === r && a[1] === c ? cellAddress(r, c) : cellAddress(a[0], a[1]) + ":" + cellAddress(r, c);
  cellEditor.value = pointState.pre + t + pointState.post;
  formulaInput.value = cellEditor.value;
  const q = (pointState.pre + t).length;
  cellEditor.setSelectionRange(q, q);
  hideAutocomplete();
  highlightFormulaRefs();
}
function highlightFormulaRefs(off) {
  qsa("#g td[class*=rh]").forEach((x) => (x.className = x.className.replace(/\brh\d\b/g, "").trim()));
  if (off || !isEditing) return;
  const v = cellEditor.value;
  if (v[0] !== "=") return;
  let n = 0;
  v.split('"').forEach((p, i) => {
    if (i % 2) return;
    p.replace(
      /(?<![\w.$!'])\$?([A-Za-z]{1,2})\$?(\d+)(?::\$?([A-Za-z]{1,2})\$?(\d+))?(?![\w(])/g,
      (m, a, b, c, d) => {
        const c1 = colIndex(a),
          r1 = +b,
          c2 = c ? colIndex(c) : c1,
          r2 = c ? +d : r1;
        for (let r = Math.min(r1, r2); r <= Math.max(r1, r2); r++)
          for (let x = Math.min(c1, c2); x <= Math.max(c1, c2); x++)
            if (cellElements[r] && cellElements[r][x]) cellElements[r][x].classList.add("rh" + (n % 4));
        n++;
        return m;
      },
    );
  });
}
/* fill handle: drag in any direction; numbers, months, days, Item1 and formulas continue */
const MON = "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split(" "),
  DAY = "Mon Tue Wed Thu Fri Sat Sun".split(" ");
function series(src, n, force) {
  const o = [],
    l = src.length,
    last = src[l - 1];
  if (l > 1 && src.every((s) => s !== "" && s[0] !== "=" && !isNaN(s))) {
    const a = +last,
      d = a - +src[l - 2];
    for (let i = 1; i <= n; i++) o.push(String(+(a + d * i).toFixed(6)));
    return o;
  }
  if (force && l === 1 && last !== "" && last[0] !== "=" && !isNaN(last)) {
    for (let i = 1; i <= n; i++) o.push(String(+last + i));
    return o;
  }
  if (l === 1 && last && last[0] !== "=") {
    for (const A of [MON, DAY]) {
      const k = A.findIndex((x) => x.toLowerCase() === last.toLowerCase());
      if (k >= 0) {
        for (let i = 1; i <= n; i++) o.push(A[(k + i) % A.length]);
        return o;
      }
    }
    const m = /^(.*?)(\d+)$/.exec(last);
    if (m && isNaN(last)) {
      for (let i = 1; i <= n; i++) o.push(m[1] + (+m[2] + i));
      return o;
    }
  }
  return null;
}
function fillCells(b, dir, len, mode) {
  const v = dir === "d" || dir === "u",
    rev = dir === "u" || dir === "l",
    n = v ? b.r2 - b.r1 + 1 : b.c2 - b.c1 + 1,
    lines = v ? b.c2 - b.c1 + 1 : b.r2 - b.r1 + 1;
  for (let li = 0; li < lines; li++) {
    const at = (p) => (v ? [b.r1 + p, b.c1 + li] : [b.r1 + li, b.c1 + p]),
      src = [];
    for (let p = 0; p < n; p++) {
      const [r, c] = at(p);
      src.push(rawValue(r, c));
    }
    const sd = rev ? [...src].reverse() : src,
      sv = mode === "copy" ? null : series(sd, len, mode === "series");
    for (let t = 1; t <= len; t++) {
      const pos = rev ? -t : n - 1 + t,
        [r, c] = at(pos);
      if (r < 1 || r > NUM_ROWS || c < 0 || c >= NUM_COLS) continue;
      const si = (t - 1) % n,
        s = sd[si],
        sp = rev ? n - 1 - si : si,
        delta = pos - sp,
        k = cellAddress(r, c),
        val = sv
          ? sv[t - 1]
          : s[0] === "="
            ? v
              ? shiftRelativeRefs(s, delta, 0)
              : shiftRelativeRefs(s, 0, delta)
            : s;
      if (val === "") delete activeSheet().d[k];
      else activeSheet().d[k] = val;
    }
  }
}
function fillTargetCells(b, dir, len) {
  const o = [],
    v = dir === "d" || dir === "u",
    n = v ? b.r2 - b.r1 + 1 : b.c2 - b.c1 + 1,
    lines = v ? b.c2 - b.c1 + 1 : b.r2 - b.r1 + 1;
  for (let li = 0; li < lines; li++)
    for (let t = 1; t <= len; t++) {
      const pos = dir === "d" || dir === "r" ? n - 1 + t : -t,
        r = v ? b.r1 + pos : b.r1 + li,
        c = v ? b.c1 + li : b.c1 + pos;
      if (r >= 1 && r <= NUM_ROWS && c >= 0 && c < NUM_COLS) o.push([r, c]);
    }
  return o;
}
const fillHandle = document.createElement("div");
fillHandle.id = "fh";
fillHandle.title = "Drag to fill";
gridScroller.appendChild(fillHandle);
fillHandle.addEventListener("pointerdown", (e) => {
  e.preventDefault();
  e.stopPropagation();
  if (isEditing) commitEdit(0, 0);
  fillHandle.setPointerCapture(e.pointerId);
  fillDrag = {
    b: selectionRect(),
    dir: "d",
    len: 0,
  };
});
fillHandle.addEventListener("pointermove", (e) => {
  if (!fillDrag) return;
  const el = document.elementFromPoint(e.clientX, e.clientY),
    t = el && el.closest && el.closest("td[data-r]");
  if (!t) return;
  const r = +t.dataset.r,
    c = +t.dataset.c,
    b = fillDrag.b,
    d = {
      d: r - b.r2,
      u: b.r1 - r,
      r: c - b.c2,
      l: b.c1 - c,
    };
  let dir = "d",
    len = 0;
  for (const k in d)
    if (d[k] > len) {
      len = d[k];
      dir = k;
    }
  fillDrag.dir = dir;
  fillDrag.len = len;
  qsa("#g td.fl").forEach((x) => x.classList.remove("fl"));
  fillTargetCells(b, dir, len).forEach(([r, c]) => cellElements[r][c].classList.add("fl"));
});
fillHandle.addEventListener("pointerup", () => {
  if (!fillDrag) return;
  const { b, dir, len } = fillDrag;
  fillDrag = null;
  qsa("#g td.fl").forEach((x) => x.classList.remove("fl"));
  if (len < 1) return;
  const keys = fillTargetCells(b, dir, len);
  if (!keys.length) return;
  pushUndo();
  const old = keys.map(([r, c]) => [cellAddress(r, c), activeSheet().d[cellAddress(r, c)]]);
  lastFill = {
    b,
    dir,
    len,
    old,
    end: keys[keys.length - 1],
  };
  fillCells(b, dir, len, "auto");
  const nb = {
    ...b,
  };
  if (dir === "d") nb.r2 = Math.min(NUM_ROWS, b.r2 + len);
  if (dir === "u") nb.r1 = Math.max(1, b.r1 - len);
  if (dir === "r") nb.c2 = Math.min(NUM_COLS - 1, b.c2 + len);
  if (dir === "l") nb.c1 = Math.max(0, b.c1 - len);
  selectRange(nb.r1, nb.c1, nb.r2, nb.c2);
  renderGrid();
  saveWorkbook();
  let f = qs("#fo");
  if (f) f.remove();
  const r = cellElements[lastFill.end[0]][lastFill.end[1]].getBoundingClientRect();
  f = document.createElement("div");
  f.id = "fo";
  f.innerHTML = '<button data-fo="copy">Copy cells</button><button data-fo="series">Fill series</button>';
  document.body.appendChild(f);
  f.style.left = Math.max(4, Math.min(r.right - 100, innerWidth - f.offsetWidth - 4)) + "px";
  f.style.top = Math.max(4, Math.min(r.bottom + 4, innerHeight - f.offsetHeight - 60)) + "px";
});
function placeFillHandle() {
  const s = selection;
  if (isEditing || !cellElements[s.r2]) fillHandle.hidden = true;
  else {
    const td = cellElements[s.r2][s.c2];
    fillHandle.hidden = false;
    fillHandle.style.left = td.offsetLeft + td.offsetWidth - 6 + "px";
    fillHandle.style.top = td.offsetTop + td.offsetHeight - 6 + "px";
  }
  stats();
}
function stats() {
  const s = selection,
    e = qs("#st");
  if (!e || isEditing || document.activeElement === formulaInput) return;
  if (s.r1 === s.r2 && s.c1 === s.c2) {
    e.textContent = "Ready";
    return;
  }
  const v = [];
  for (let r = s.r1; r <= s.r2; r++)
    for (let c = s.c1; c <= s.c2; c++) {
      try {
        const x = cellValue(activeSheet(), cellAddress(r, c));
        if (typeof x === "number") v.push(x);
      } catch (_) {}
    }
  e.textContent =
    `${(s.r2 - s.r1 + 1) * (s.c2 - s.c1 + 1)} cells` +
    (v.length
      ? ` · Sum ${+sumOf(v).toFixed(6)} · Average ${+(sumOf(v) / v.length).toFixed(4)} · Count ${v.length} · Min ${Math.min(...v)} · Max ${Math.max(...v)}`
      : "");
}
/* column resize (mouse: drag the right edge of a column letter) */
const columnWidth = (c) =>
  (activeSheet().hc || {})[c]
    ? 0
    : Math.round(
        ((activeSheet().w || {})[c] || (matchMedia("(max-width:760px)").matches ? 88 : 96)) * zoomLevel,
      );
const rowNumberWidth = () => Math.round(46 * zoomLevel);
function columnGroupHtml() {
  const rn = rowNumberWidth();
  let t = rn,
    h = `<colgroup><col style="width:${rn}px">`;
  for (let c = 0; c < NUM_COLS; c++) {
    const w = columnWidth(c);
    t += w;
    h += `<col style="width:${w}px">`;
  }
  gridTable.style.width = t + "px";
  return h + "</colgroup>";
}
function applyColumnWidths() {
  const cs = gridTable.querySelectorAll("col");
  if (cs.length < NUM_COLS + 1) return;
  const rn = rowNumberWidth();
  cs[0].style.width = rn + "px";
  document.documentElement.style.setProperty("--rnw", rn + "px");
  let t = rn;
  for (let c = 0; c < NUM_COLS; c++) {
    const w = columnWidth(c);
    cs[c + 1].style.width = w + "px";
    t += w;
  }
  gridTable.style.width = t + "px";
  placeFillHandle();
}
addEventListener("pointermove", (e) => {
  if (!columnResize) return;
  (activeSheet().w = activeSheet().w || {})[columnResize.c] = Math.max(
    40,
    Math.round((columnResize.w + e.clientX - columnResize.x) / zoomLevel),
  );
  applyColumnWidths();
});
addEventListener("pointerup", () => {
  if (columnResize) {
    columnResize = null;
    saveWorkbook();
  }
});
/* sample datasets */
const DATASET_EMPLOYEES = [
  ["ID", "Name", "Dept", "City", "Salary", "Marks"],
  [101, "Rahul Verma", "HR", "Indore", 32000, 72],
  [102, "Priya Sharma", "Finance", "Bhopal", 41000, 38],
  [103, "Amit Patel", "IT", "Indore", 55000, 85],
  [104, "Neha Singh", "HR", "Satna", 28000, 40],
  [105, "Rohit Yadav", "Sales", "Jabalpur", 36000, 55],
  [106, "Sneha Joshi", "IT", "Indore", 62000, 91],
  [107, "Vikram Rao", "Finance", "Indore", 47000, 33],
  [108, "Anjali Mishra", "HR", "Indore", 30000, 64],
];
const DATASET_SALES = [
  ["Product", "Region", "Month", "Units", "Amount"],
  ["Laptop", "Central", "Jan", 8, 480000],
  ["Phone", "Central", "Jan", 20, 300000],
  ["Tablet", "West", "Jan", 12, 180000],
  ["Laptop", "North", "Feb", 5, 300000],
  ["Phone", "West", "Feb", 15, 225000],
  ["Tablet", "Central", "Feb", 9, 135000],
  ["Laptop", "West", "Mar", 7, 420000],
  ["Phone", "North", "Mar", 18, 270000],
];
const DATASET_HR = [
  ["EmpID", "Name", "Dept", "City", "Salary", "Rating", "Attend%"],
  [1001, "Aarav Tiwari", "IT", "Indore", 68000, 4, 96],
  [1002, "Kavya Pandey", "HR", "Satna", 31000, 3, 91],
  [1003, "Rohan Dubey", "Sales", "Bhopal", 42000, 5, 98],
  [1004, "Pooja Gupta", "Finance", "Indore", 52000, 4, 94],
  [1005, "Manish Soni", "Ops", "Jabalpur", 29000, 2, 85],
  [1006, "Ritu Agrawal", "IT", "Bhopal", 74000, 5, 97],
  [1007, "Sandeep Kushwaha", "Sales", "Rewa", 36000, 3, 89],
  [1008, "Divya Chouhan", "HR", "Indore", 38000, 4, 95],
  [1009, "Nitin Saxena", "Finance", "Bhopal", 61000, 4, 92],
  [1010, "Isha Patel", "Ops", "Satna", 27000, 3, 90],
  [1011, "Karan Mehra", "IT", "Jabalpur", 58000, 3, 88],
  [1012, "Swati Dwivedi", "Sales", "Indore", 45000, 4, 96],
  [1013, "Alok Namdeo", "Finance", "Satna", 49000, 2, 84],
  [1014, "Tanvi Rathore", "HR", "Bhopal", 34000, 5, 99],
  [1015, "Vivek Choubey", "Ops", "Indore", 31000, 4, 93],
  [1016, "Meena Sahu", "Sales", "Jabalpur", 39000, 2, 82],
  [1017, "Harsh Vyas", "IT", "Indore", 78000, 5, 98],
  [1018, "Neelam Bansal", "Finance", "Rewa", 46000, 3, 90],
  [1019, "Yash Kori", "HR", "Jabalpur", 29000, 3, 87],
  [1020, "Simran Kaur", "Sales", "Satna", 41000, 4, 95],
];
function loadDataset(rows) {
  if (!confirm("Replace this sheet with the sample dataset? You can Undo.")) return;
  pushUndo();
  const d = {},
    f = {};
  rows.forEach((r, i) =>
    r.forEach((v, j) => {
      if (j < NUM_COLS) d[colLetter(j) + (i + 1)] = String(v);
    }),
  );
  rows[0].forEach(
    (_, j) =>
      (f[colLetter(j) + 1] = {
        b: 1,
      }),
  );
  activeSheet().d = d;
  activeSheet().f = f;
  calcCache = {};
  selectRange(1, 0);
  renderGrid();
  saveWorkbook();
  showToast("Dataset loaded", "Undo", undo);
}
actions["ds-emp"] = () => loadDataset(DATASET_EMPLOYEES);
actions["ds-hr"] = () => loadDataset(DATASET_HR);
actions["ds-sales"] = () => loadDataset(DATASET_SALES);
