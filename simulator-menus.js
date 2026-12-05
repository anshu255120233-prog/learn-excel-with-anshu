/**
 * simulator-menus.js
 * Menu bar and data tools: conditional formatting, filters, data validation, dropdowns and checkboxes,
 * sorting, data cleanup, CSV import and export, and the MENU_BAR definition.
 *
 * Learn Excel with Anshu: Practical Simulator. Load order is set in simulator.html;
 * these are plain scripts that share one global scope.
 */

/* Font sizes offered by the menus and stepped through by the A▲ / A▼ buttons (the size box accepts any value from 1 to 400). */
const FONT_SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72, 96, 120, 160, 200, 300, 400];
const ZOOM_STEPS = [0.25, 0.33, 0.5, 0.67, 0.75, 0.9, 1, 1.1, 1.25, 1.5, 1.75, 2, 2.5, 3, 4];
let zoomLevel = 1,
  autocompleteOn = true;
const escapeHtml = (x) => String(x).replace(/&/g, "&amp;").replace(/"/g, "&quot;").replace(/</g, "&lt;"),
  dialogError = (m) => (showToast(m), false);
const safeCellValue = (r, c) => {
  try {
    return cellValue(activeSheet(), cellAddress(r, c));
  } catch (e) {
    return "";
  }
};
function lastDataRow() {
  let m = 1;
  for (const k in activeSheet().d) m = Math.max(m, +k.replace(/\D/g, ""));
  return m;
}
function parseRange(x) {
  const m = /^\s*([A-Z]{1,2})(\d+)(?::([A-Z]{1,2})(\d+))?\s*$/i.exec(x || "");
  if (!m) return null;
  const c1 = colIndex(m[1]),
    r1 = +m[2],
    c2 = m[3] ? colIndex(m[3]) : c1,
    r2 = m[4] ? +m[4] : r1;
  if (c1 >= NUM_COLS || c2 >= NUM_COLS) return null;
  return {
    c1: Math.min(c1, c2),
    c2: Math.max(c1, c2),
    r1: Math.min(r1, r2),
    r2: Math.min(NUM_ROWS, Math.max(r1, r2)),
  };
}
const rangeToText = (b) =>
  cellAddress(b.r1, b.c1) + (b.r1 === b.r2 && b.c1 === b.c2 ? "" : ":" + cellAddress(b.r2, b.c2));
function displayText(k) {
  const sh = activeSheet(),
    f = sh.f[k] || {};
  let v;
  try {
    v = cellValue(sh, k);
  } catch (e) {
    return [e.message, "err"];
  }
  if (v === "") return ["", ""];
  if (f.cb && typeof v === "boolean") return [v ? "☑" : "☐", "cb"];
  if (typeof v === "boolean") return [v ? "TRUE" : "FALSE", ""];
  if (typeof v !== "number") return [String(v), ""];
  const l = (x, d) =>
    x.toLocaleString("en-IN", {
      minimumFractionDigits: d,
      maximumFractionDigits: d,
    });
  let s;
  if (f.n === "cur") s = "₹" + l(v, f.dp ?? 2);
  else if (f.n === "n2") s = l(v, f.dp ?? 2);
  else if (f.n === "pct") s = (v * 100).toFixed(f.dp ?? 1) + "%";
  else if (f.n === "date") {
    const d = new Date(Math.round((v - 25569) * 864e5));
    s = isNaN(d) ? String(v) : d.toLocaleDateString("en-GB");
  } else s = f.dp != null ? v.toFixed(f.dp) : String(+v.toPrecision(11));
  return [s, "num"];
}
/* conditional formatting */
const CONDITIONAL_RULE_NAMES = {
  gt: "Greater than",
  lt: "Less than",
  btw: "Between",
  eq: "Equal to",
  has: "Text that contains",
  dup: "Duplicate values",
  top: "Top N items",
  bot: "Bottom N items",
  avgp: "Above average",
  avgm: "Below average",
  empty: "Is empty",
  nempty: "Is not empty",
  bar: "Data bars",
  scale: "Color scale",
  icon: "Icon set",
  alt: "Alternating colors",
};
const svgI = (x) =>
    "data:image/svg+xml," +
    encodeURIComponent("<svg xmlns='http://www.w3.org/2000/svg' viewBox='0 0 16 16'>" + x + "</svg>"),
  ICON_SETS = {
    arrows: [
      svgI("<path d='M8 14L2 5h12z' fill='#d93025'/>"),
      svgI("<path d='M2 8l8-6v12z' fill='#f9ab00'/>"),
      svgI("<path d='M8 2l6 9H2z' fill='#188038'/>"),
    ],
    lights: ["#d93025", "#f9ab00", "#188038"].map((c) =>
      svgI("<circle cx='8' cy='8' r='6' fill='" + c + "'/>"),
    ),
  };
const hexRGB = (h) => [1, 3, 5].map((i) => parseInt(h.slice(i, i + 2), 16));
function interpolateColor(cols, p) {
  const n = cols.length - 1,
    x = Math.min(n - 1e-9, p * n),
    i = Math.floor(x),
    t = x - i,
    a = hexRGB(cols[i]),
    b = hexRGB(cols[Math.min(n, i + 1)]);
  return "rgb(" + a.map((v, k) => Math.round(v + (b[k] - v) * t)).join(",") + ")";
}
function conditionalStats(q) {
  const g = q.rng,
    v = [],
    cnt = {};
  for (let c = g.c1; c <= g.c2; c++)
    for (let y = g.r1; y <= g.r2; y++) {
      const x = safeCellValue(y, c);
      if (x !== "") {
        cnt[x] = (cnt[x] || 0) + 1;
        if (typeof x === "number") v.push(x);
      }
    }
  const t = v.sort((a, b) => a - b);
  return {
    cnt,
    s: t,
    min: t[0],
    max: t[t.length - 1],
    avg: t.length ? sumOf(t) / t.length : 0,
  };
}
function conditionalStyle(q, r, c, st) {
  const g = q.rng;
  if (c < g.c1 || c > g.c2 || r < g.r1 || r > g.r2) return "";
  const v = safeCellValue(r, c),
    n = typeof v === "number" ? v : NaN,
    col = (q.bg ? "background:" + q.bg + ";" : "") + (q.c ? "color:" + q.c + ";" : "");
  switch (q.op) {
    case "alt":
      return (r - g.r1) % 2 === 1 ? col : "";
    case "gt":
      return n > +q.v ? col : "";
    case "lt":
      return n < +q.v ? col : "";
    case "btw":
      return n >= +q.v && n <= +q.v2 ? col : "";
    case "eq":
      return (
        typeof v === "number" && q.v !== "" && !isNaN(+q.v)
          ? n === +q.v
          : String(v).toLowerCase() === String(q.v).toLowerCase()
      )
        ? col
        : "";
    case "has":
      return v !== "" && String(v).toLowerCase().includes(String(q.v).toLowerCase()) ? col : "";
    case "empty":
      return v === "" ? col : "";
    case "nempty":
      return v !== "" ? col : "";
    case "dup":
      return v !== "" && st.cnt[v] > 1 ? col : "";
    case "top":
      return !isNaN(n) && n >= st.s[Math.max(0, st.s.length - (+q.v || 10))] ? col : "";
    case "bot":
      return !isNaN(n) && n <= st.s[Math.min(st.s.length - 1, (+q.v || 10) - 1)] ? col : "";
    case "avgp":
      return !isNaN(n) && n > st.avg ? col : "";
    case "avgm":
      return !isNaN(n) && n < st.avg ? col : "";
    case "bar": {
      if (isNaN(n)) return "";
      const lo = Math.min(0, st.min),
        pc = st.max === lo ? 100 : ((n - lo) / (st.max - lo)) * 100;
      return `background:linear-gradient(90deg,${q.bg} ${pc}%,transparent ${pc}%);`;
    }
    case "scale":
      return isNaN(n)
        ? ""
        : "background:" +
            interpolateColor(q.cols, st.max === st.min ? 0.5 : (n - st.min) / (st.max - st.min)) +
            ";color:#202124;";
    case "icon": {
      if (isNaN(n)) return "";
      const pc = st.max === st.min ? 1 : (n - st.min) / (st.max - st.min);
      return `background-image:url("${ICON_SETS[q.set][pc < 1 / 3 ? 0 : pc < 2 / 3 ? 1 : 2]}");background-repeat:no-repeat;background-position:4px center;background-size:13px;padding-left:22px;`;
    }
  }
  return "";
}
const conditionalRange = () => {
  const b = selectionRect();
  return b.c1 === b.c2 && b.r1 === b.r2
    ? {
        c1: b.c1,
        c2: b.c1,
        r1: 2,
        r2: Math.max(2, lastDataRow()),
      }
    : b;
};
function addConditionalRule(q) {
  pushUndo();
  (activeSheet().cf = activeSheet().cf || []).push(q);
  renderGrid();
  saveWorkbook();
}
function openConditionalDialog(op) {
  const b = conditionalRange(),
    num = op === "top" || op === "bot";
  openDialog(
    "Conditional formatting: " + CONDITIONAL_RULE_NAMES[op],
    `<label>Apply to range <input id="cf_r" value="${rangeToText(b)}"></label>${["dup", "empty", "nempty"].includes(op) ? "" : `<input id="cf_v" placeholder="${num ? "N (e.g. 10)" : "value"}" value="${num ? 10 : ""}">`}${op === "btw" ? '<input id="cf_w" placeholder="and">' : ""}<label>Fill <input type="color" id="cf_b" value="#ffc7ce"></label> <label>Text <input type="color" id="cf_c" value="#9c0006"></label>`,
    () => {
      const rng = parseRange(qs("#cf_r").value);
      if (!rng) return dialogError("Enter a range like F2:F21.");
      const v = qs("#cf_v") ? qs("#cf_v").value : "",
        w = qs("#cf_w") ? qs("#cf_w").value : "";
      if (!["dup", "empty", "nempty"].includes(op) && v === "") return dialogError("Enter a value.");
      if (op === "btw" && w === "") return dialogError("Enter the second value.");
      addConditionalRule({
        rng,
        op,
        v,
        v2: w,
        bg: qs("#cf_b").value,
        c: qs("#cf_c").value,
      });
    },
    "Done",
  );
}
function openConditionalManager() {
  const cf = activeSheet().cf || [];
  openDialog(
    "Conditional format rules",
    cf.length
      ? cf
          .map(
            (q, i) =>
              `<div class="row"><span>${i + 1}. ${CONDITIONAL_RULE_NAMES[q.op]} ${escapeHtml(q.v || "")} <small>${rangeToText(q.rng)}</small></span><button data-cfdel="${i}">✕</button></div>`,
          )
          .join("")
      : "<p>No rules yet.</p>",
  );
}
/* filter */
function rowMatchesFilter(r) {
  const fl = activeSheet().flt || {};
  for (const c in fl) {
    const q = fl[c],
      v = String(displayText(cellAddress(r, +c))[0]);
    if (q.vals && !q.vals.includes(v)) return false;
    if (q.op) {
      const x = q.v || "",
        n = +v,
        m = +x,
        l = v.toLowerCase(),
        xl = x.toLowerCase(),
        ok =
          q.op === "has"
            ? l.includes(xl)
            : q.op === "eq"
              ? l === xl
              : q.op === "ne"
                ? l !== xl
                : q.op === "gt"
                  ? v !== "" && n > m
                  : v !== "" && n < m;
      if (!ok) return false;
    }
  }
  return true;
}
function openFilterDialog(c) {
  const last = lastDataRow(),
    seen = new Map();
  for (let r = 2; r <= last; r++) {
    const v = String(displayText(cellAddress(r, c))[0]);
    seen.set(v, (seen.get(v) || 0) + 1);
  }
  const vals = [...seen.keys()].sort((a, b) =>
      a.localeCompare(b, undefined, {
        numeric: true,
        sensitivity: "base",
      }),
    ),
    f = (activeSheet().flt || {})[c] || {},
    set = f.vals ? new Set(f.vals) : null;
  const d = openDialog(
    `Filter · column ${colLetter(c)} · ${escapeHtml(rawValue(1, c))}`,
    `<div class="row"><button data-fs="asc">Sort A→Z</button><button data-fs="desc">Sort Z→A</button></div><div class="row"><select id="fp-o"><option value="">No condition</option>${[
      ["has", "Text contains"],
      ["eq", "Is equal to"],
      ["ne", "Is not equal to"],
      ["gt", "Greater than"],
      ["lt", "Less than"],
    ]
      .map(([k, l]) => `<option value="${k}" ${f.op === k ? "selected" : ""}>${l}</option>`)
      .join(
        "",
      )}</select><input id="fp-v" value="${escapeHtml(f.v || "")}" placeholder="value" style="width:140px"></div><input id="fp-s" placeholder="Search values"><div class="row"><button id="fp-a">Select all</button><button id="fp-n">Clear</button><button id="fp-x">Clear filter</button></div><div id="fp-l" style="max-height:28vh;overflow:auto">${vals.map((v) => `<label style="display:block;padding:3px 0"><input type="checkbox" style="width:auto" value="${escapeHtml(v)}" ${!set || set.has(v) ? "checked" : ""}> ${escapeHtml(v || "(Blanks)")} <span style="color:var(--mut)">(${seen.get(v)})</span></label>`).join("")}</div>`,
    () => {
      const cbs = qsa("#fp-l input"),
        chk = cbs.filter((x) => x.checked).map((x) => x.value),
        op = qs("#fp-o").value,
        fl = (activeSheet().flt = activeSheet().flt || {});
      if (chk.length === cbs.length && !op) delete fl[c];
      else
        fl[c] = {
          vals: chk.length === cbs.length ? null : chk,
          op,
          v: qs("#fp-v").value,
        };
      activeSheet().fon = true;
      renderGrid();
      saveWorkbook();
    },
    "OK",
  );
  d.querySelectorAll("[data-fs]").forEach(
    (b) =>
      (b.onclick = () => {
        closeDialog();
        sortRowRange(2, lastDataRow(), 0, NUM_COLS - 1, c, b.dataset.fs === "asc" ? 1 : -1);
      }),
  );
  qs("#fp-a").onclick = () => qsa("#fp-l input").forEach((x) => (x.checked = true));
  qs("#fp-n").onclick = () => qsa("#fp-l input").forEach((x) => (x.checked = false));
  qs("#fp-x").onclick = () => {
    if (activeSheet().flt) delete activeSheet().flt[c];
    closeDialog();
    renderGrid();
    saveWorkbook();
  };
  qs("#fp-s").oninput = (e) => {
    const q = e.target.value.toLowerCase();
    qsa("#fp-l label").forEach(
      (l) => (l.style.display = l.textContent.toLowerCase().includes(q) ? "" : "none"),
    );
  };
}
function renderGrid() {
  calcCache = {};
  const sh = activeSheet(),
    cf = sh.cf || [],
    st = cf.map((q) =>
      ["dup", "top", "bot", "avgp", "avgm", "bar", "scale", "icon"].includes(q.op)
        ? conditionalStats(q)
        : null,
    ),
    fon = sh.fon,
    lr = fon ? lastDataRow() : 0,
    frz = sh.frz || "";
  gridTable.classList.toggle("fr", frz.includes("r"));
  gridTable.classList.toggle("fc", frz.includes("c"));
  for (let r = 1; r <= NUM_ROWS; r++) {
    const hide = (fon && r > 1 && r <= lr && !rowMatchesFilter(r)) || (sh.hr || {})[r];
    gridTable.rows[r].style.display = hide ? "none" : "";
    if (hide) continue;
    const rhR = rowHeight(r);
    gridTable.rows[r].cells[0].style.height = rhR ? rhR + "px" : "";
    for (let c = 0; c < NUM_COLS; c++) {
      const td = cellElements[r][c],
        k = colLetter(c) + r,
        f = sh.f[k],
        [t, cl] = displayText(k);
      td.textContent = t;
      td.className =
        cl +
        (f
          ? (f.b ? " b" : "") +
            (f.i ? " i" : "") +
            (f.u ? " u" : "") +
            (f.s ? " s" : "") +
            (f.cb ? " cbx" : "") +
            (f.w ? " w" : "") +
            (f.dv && f.dv.t === "list" ? " ddc" : "")
          : "") +
        (fon && r === 1 && sh.d[k] ? " fbtn" : "");
      let x = f
        ? (f.bg ? "background:" + f.bg + ";" : "") +
          (f.c ? "color:" + f.c + ";" : "") +
          (f.al ? "text-align:" + f.al + ";" : "") +
          (f.fs ? "font-size:" + f.fs * zoomLevel + "px;" : "")
        : "";
      cf.forEach((q, i) => (x += conditionalStyle(q, r, c, st[i])));
      x += borderStyle(f) + (rhR ? `height:${rhR}px;` : "");
      td.style.cssText = x;
      applyMergeToCell(td, sh, r, c);
    }
  }
  updateHeaderVisibility(sh);
  renderObjects();
  paintSelection();
  syncFormulaBar();
}
/* validation / dropdown / checkbox */
const VALIDATION_OPERATORS = {
    bw: "between",
    nb: "not between",
    eq: "equal to",
    ne: "not equal to",
    gt: "greater than",
    lt: "less than",
    ge: "at least",
    le: "at most",
  },
  dvCmp = (o, x, a, b) =>
    o === "bw"
      ? x >= a && x <= b
      : o === "nb"
        ? x < a || x > b
        : o === "eq"
          ? x === a
          : o === "ne"
            ? x !== a
            : o === "gt"
              ? x > a
              : o === "lt"
                ? x < a
                : o === "ge"
                  ? x >= a
                  : x <= a;
function validationItems(d) {
  if (d.src) {
    const g = parseRange(d.src);
    if (!g) return [];
    const o = [];
    for (let c = g.c1; c <= g.c2; c++)
      for (let r = g.r1; r <= g.r2; r++) {
        const v = safeCellValue(r, c);
        if (v !== "") o.push(String(v));
      }
    return o;
  }
  return d.items || [];
}
function validationAccepts(d, v) {
  v = String(v);
  const n = +v;
  switch (d.t) {
    case "list":
      return validationItems(d).some((x) => x.toLowerCase() === v.toLowerCase());
    case "whole":
      return v.trim() !== "" && Number.isInteger(n) && dvCmp(d.op, n, d.a, d.b);
    case "dec":
      return v.trim() !== "" && !isNaN(n) && dvCmp(d.op, n, d.a, d.b);
    case "len":
      return dvCmp(d.op, v.length, d.a, d.b);
  }
  return true;
}
function dvDescr(d) {
  if (d.t === "list") return "one of: " + validationItems(d).join(", ");
  return (
    {
      whole: "a whole number",
      dec: "a number",
      len: "text with a length",
    }[d.t] +
    " " +
    VALIDATION_OPERATORS[d.op] +
    " " +
    (["bw", "nb"].includes(d.op) ? d.a + " and " + d.b : d.a)
  );
}
function setCellValue(r, c, v) {
  const k = cellAddress(r, c),
    d = activeSheet().d,
    f = activeSheet().f[k];
  if ((d[k] || "") === v) return false;
  if (f && f.dv && v !== "" && !validationAccepts(f.dv, v)) {
    const m = f.dv.em || "Please enter " + dvDescr(f.dv) + ".";
    if ((f.dv.style || "stop") === "stop") {
      showToast("⛔ " + m);
      return false;
    }
    showToast("⚠ " + m);
  }
  pushUndo();
  if (v === "") delete d[k];
  else d[k] = v;
  return true;
}
function openDropdownList(el) {
  const f = activeSheet().f[cellAddress(+el.dataset.r, +el.dataset.c)],
    r = el.getBoundingClientRect();
  openMenu(
    validationItems(f.dv).map((x) => [escapeHtml(x), "dvp:" + escapeHtml(x)]),
    r.left,
    r.bottom,
  );
}
document.addEventListener("click", (e) => {
  let b = e.target.closest('[data-a^="dvp:"]');
  if (b && setCellValue(selection.ar, selection.ac, b.dataset.a.slice(4))) {
    renderGrid();
    saveWorkbook();
  }
  b = e.target.closest("[data-cfdel]");
  if (b) {
    activeSheet().cf.splice(+b.dataset.cfdel, 1);
    renderGrid();
    saveWorkbook();
    openConditionalManager();
  }
});
function openValidationDialog() {
  const b = selectionRect();
  openDialog(
    "Data validation",
    `<p style="color:var(--mut)">Cells: ${rangeToText(b)}</p><select id="dv_t"><option value="any">Any value (remove rule)</option><option value="list">List (type items)</option><option value="listr">List (from range)</option><option value="whole">Whole number</option><option value="dec">Decimal</option><option value="len">Text length</option></select><select id="dv_o">${Object.entries(
      VALIDATION_OPERATORS,
    )
      .map(([k, v]) => `<option value="${k}">${v}</option>`)
      .join(
        "",
      )}</select><input id="dv_a" placeholder="min / value"><input id="dv_b" placeholder="max (for between)"><input id="dv_i" placeholder="List items: Yes, No, Maybe"><input id="dv_r" placeholder="List range e.g. K2:K9"><select id="dv_s"><option value="stop">Error alert: Stop (reject)</option><option value="warn">Error alert: Warning (allow)</option></select><input id="dv_m" placeholder="Error message (optional)">`,
    () => {
      const t0 = qs("#dv_t").value;
      if (t0 === "any") {
        applyFormat((o) => {
          delete o.dv;
        });
        return;
      }
      const sp = {
        t: t0 === "listr" ? "list" : t0,
        op: qs("#dv_o").value,
        a: +qs("#dv_a").value,
        b: +qs("#dv_b").value,
        style: qs("#dv_s").value,
        em: qs("#dv_m").value,
      };
      if (t0 === "list") {
        sp.items = qs("#dv_i")
          .value.split(",")
          .map((x) => x.trim())
          .filter(Boolean);
        if (!sp.items.length) return dialogError("Add the list items.");
      } else if (t0 === "listr") {
        if (!parseRange(qs("#dv_r").value)) return dialogError("Enter a range like K2:K9.");
        sp.src = qs("#dv_r").value.toUpperCase();
      } else if (qs("#dv_a").value === "") return dialogError("Enter a value.");
      applyFormat((o) => {
        o.dv = sp;
      });
    },
    "Save",
  );
}
/* sorting + data cleanup */
function sortRowRange(r1, r2, c1, c2, col, dir) {
  if (r2 <= r1) return;
  pushUndo();
  const rows = [];
  for (let r = r1; r <= r2; r++) {
    const o = [],
      f = [];
    for (let c = c1; c <= c2; c++) {
      o.push(rawValue(r, c));
      f.push(activeSheet().f[cellAddress(r, c)]);
    }
    rows.push({
      r,
      o,
      f,
      v: safeCellValue(r, col),
    });
  }
  rows.sort((a, b) => {
    const x = a.v,
      y = b.v;
    if (x === "" || y === "") return x === "" && y === "" ? 0 : x === "" ? 1 : -1;
    return (
      (typeof x === "number" && typeof y === "number"
        ? x - y
        : String(x).localeCompare(String(y), undefined, {
            numeric: true,
            sensitivity: "base",
          })) * dir
    );
  });
  rows.forEach((w, i) =>
    w.o.forEach((s, j) => {
      const k = cellAddress(r1 + i, c1 + j);
      if (s === "") delete activeSheet().d[k];
      else activeSheet().d[k] = s[0] === "=" ? shiftRelativeRefs(s, r1 + i - w.r, 0) : s;
      if (w.f[j]) activeSheet().f[k] = w.f[j];
      else delete activeSheet().f[k];
    }),
  );
  renderGrid();
  saveWorkbook();
  showToast("Sorted");
}
function dataRegion() {
  let c2 = 0;
  for (const k in activeSheet().d) c2 = Math.max(c2, colIndex(k.match(/[A-Z]+/)[0]));
  return {
    c1: 0,
    c2,
    r1: 2,
    r2: lastDataRow(),
  };
}
const cleanupRange = () => {
  const b = selectionRect();
  return b.c1 === b.c2 && b.r1 === b.r2 ? dataRegion() : b;
};
function transformRawValues(fn, msg) {
  pushUndo();
  const b = cleanupRange();
  let n = 0;
  for (let c = b.c1; c <= b.c2; c++)
    for (let r = b.r1; r <= b.r2; r++) {
      const k = cellAddress(r, c),
        v = activeSheet().d[k];
      if (v && v[0] !== "=") {
        const w = fn(v);
        if (w !== v) {
          activeSheet().d[k] = w;
          n++;
        }
      }
    }
  renderGrid();
  saveWorkbook();
  showToast(n + " cell(s) " + msg);
}
function removeBlankOrDuplicateRows(dedupe) {
  const g = cleanupRange();
  pushUndo();
  const seen = new Set(),
    keep = [];
  for (let r = g.r1; r <= g.r2; r++) {
    const row = [];
    for (let c = g.c1; c <= g.c2; c++) row.push(rawValue(r, c));
    if (row.every((x) => x === "")) continue;
    const key = row.map((x) => x.toLowerCase()).join("\u0001");
    if (dedupe && seen.has(key)) continue;
    seen.add(key);
    keep.push({
      row,
      r,
    });
  }
  const removed = g.r2 - g.r1 + 1 - keep.length;
  for (let r = g.r1; r <= g.r2; r++)
    for (let c = g.c1; c <= g.c2; c++) delete activeSheet().d[cellAddress(r, c)];
  keep.forEach((w, i) =>
    w.row.forEach((v, j) => {
      if (v !== "")
        activeSheet().d[cellAddress(g.r1 + i, g.c1 + j)] =
          v[0] === "=" ? shiftRelativeRefs(v, g.r1 + i - w.r, 0) : v;
    }),
  );
  renderGrid();
  saveWorkbook();
  showToast(removed + (dedupe ? " duplicate/blank" : " blank") + " row(s) removed");
}
const properCase = (v) => v.toLowerCase().replace(/(^|[\s\-'])\S/g, (m) => m.toUpperCase());
function showColumnStats() {
  const b0 = selectionRect(),
    one = b0.c1 === b0.c2 && b0.r1 === b0.r2,
    b = one
      ? {
          c1: b0.c1,
          c2: b0.c1,
          r1: 2,
          r2: Math.max(2, lastDataRow()),
        }
      : b0;
  let h = "";
  for (let c = b.c1; c <= Math.min(b.c2, b.c1 + 3); c++) {
    const v = [];
    for (let r = b.r1; r <= b.r2; r++) {
      const x = safeCellValue(r, c);
      if (x !== "") v.push(x);
    }
    const n = v.filter((x) => typeof x === "number"),
      cnt = {};
    v.forEach((x) => (cnt[x] = (cnt[x] || 0) + 1));
    const top = Object.entries(cnt)
      .sort((a, b) => b[1] - a[1])
      .slice(0, 3)
      .map((x) => x[0] + " (" + x[1] + ")")
      .join(", ");
    h += `<h4>Column ${colLetter(c)}</h4><p>Values: <b>${v.length}</b> · Numbers: <b>${n.length}</b> · Distinct: <b>${new Set(v).size}</b>${n.length ? ` · Sum: <b>${+sumOf(n).toFixed(4)}</b> · Avg: <b>${+(sumOf(n) / n.length).toFixed(4)}</b> · Min: <b>${Math.min(...n)}</b> · Max: <b>${Math.max(...n)}</b>` : ""}<br>Most common: ${escapeHtml(top || "-")}</p>`;
  }
  openDialog("Column stats", h || "<p>No data.</p>");
}
function openSplitDialog() {
  openDialog(
    "Split text to columns",
    `<p>Column ${colLetter(selectionRect().c1)}. Results go to the columns on the right.</p><select id="sp_s"><option value=",">Comma</option><option value=";">Semicolon</option><option value=" ">Space</option><option value="-">Hyphen</option><option value="c">Custom…</option></select><input id="sp_c" placeholder="custom separator">`,
    () => {
      const b = selectionRect(),
        sep = qs("#sp_s").value === "c" ? qs("#sp_c").value : qs("#sp_s").value;
      if (!sep) return dialogError("Enter a separator.");
      pushUndo();
      const r2 = b.r1 === b.r2 ? Math.max(b.r1, lastDataRow()) : b.r2;
      for (let r = b.r1; r <= r2; r++) {
        const v = rawValue(r, b.c1);
        if (!v || v[0] === "=") continue;
        v.split(sep).forEach((p, j) => {
          if (b.c1 + j < NUM_COLS) activeSheet().d[cellAddress(r, b.c1 + j)] = p.trim();
        });
      }
      renderGrid();
      saveWorkbook();
    },
    "Split",
  );
}
function openDropdownDialog() {
  openDialog(
    "Dropdown",
    `<p>Cells: ${rangeToText(selectionRect())}</p><input id="dd_i" placeholder="Items: Yes, No, Maybe">`,
    () => {
      const it = qs("#dd_i")
        .value.split(",")
        .map((x) => x.trim())
        .filter(Boolean);
      if (!it.length) return dialogError("Add at least one item.");
      applyFormat((o) => {
        o.dv = {
          t: "list",
          items: it,
        };
      });
    },
    "Done",
  );
}
/* csv */
function parseCsv(t) {
  const rows = [];
  let r = [],
    f = "",
    q = false;
  for (let i = 0; i < t.length; i++) {
    const c = t[i];
    if (q) {
      if (c === '"') {
        if (t[i + 1] === '"') {
          f += '"';
          i++;
        } else q = false;
      } else f += c;
    } else if (c === '"') q = true;
    else if (c === ",") {
      r.push(f);
      f = "";
    } else if (c === "\n" || c === "\r") {
      if (c === "\r" && t[i + 1] === "\n") i++;
      r.push(f);
      rows.push(r);
      r = [];
      f = "";
    } else f += c;
  }
  if (f !== "" || r.length) {
    r.push(f);
    rows.push(r);
  }
  return rows;
}
function downloadCsv() {
  let last = 1,
    w = 1;
  for (const k in activeSheet().d) {
    last = Math.max(last, +k.replace(/\D/g, ""));
    w = Math.max(w, colIndex(k.match(/[A-Z]+/)[0]) + 1);
  }
  const rows = [];
  for (let r = 1; r <= last; r++) {
    const o = [];
    for (let c = 0; c < w; c++) o.push(displayText(cellAddress(r, c))[0]);
    rows.push(o);
  }
  const csv = rows
      .map((r) => r.map((v) => (/[",\n]/.test(v) ? '"' + v.replace(/"/g, '""') + '"' : v)).join(","))
      .join("\n"),
    a = document.createElement("a");
  a.href = URL.createObjectURL(
    new Blob([csv], {
      type: "text/csv",
    }),
  );
  a.download = activeSheet().name + ".csv";
  document.body.appendChild(a);
  a.click();
  a.remove();
  showToast("CSV downloaded");
}
const cin = document.createElement("input");
cin.type = "file";
cin.accept = ".csv,text/csv";
cin.hidden = true;
document.body.appendChild(cin);
cin.onchange = () => {
  const f = cin.files[0];
  if (!f) return;
  const fr = new FileReader();
  fr.onload = () => {
    const rows = parseCsv(String(fr.result).replace(/^\uFEFF/, "")),
      d = {};
    pushUndo();
    rows.slice(0, NUM_ROWS).forEach((w, i) =>
      w.slice(0, NUM_COLS).forEach((v, j) => {
        if (v !== "") d[colLetter(j) + (i + 1)] = v;
      }),
    );
    activeSheet().d = d;
    activeSheet().f = {};
    calcCache = {};
    renderGrid();
    saveWorkbook();
    showToast("Imported " + f.name);
  };
  fr.readAsText(f);
  cin.value = "";
};
/* practice datasets */
const DATASET_MESSY_CUSTOMERS = [
  ["ID", "Name", "Email", "Phone", "City", "Amount"],
  ["C101", "  rahul   VERMA ", " Rahul.Verma@GMAIL.com ", "98270-12345", "indore ", "₹1,200"],
  ["C102", "priya sharma", "PRIYA@Yahoo.com", "+91 94251 22334", "BHOPAL", "₹ 850"],
  ["C103", "AMIT patel", "amit.patel@gmail.com", "9876543210", "Indore", "2,400"],
  ["C104", "Neha  Singh", "neha@outlook.com ", "+91-70001-12233", "satna", "₹1,750"],
  ["C103", "AMIT patel", "amit.patel@gmail.com", "9876543210", "Indore", "2,400"],
  ["C105", "rohit yadav", "Rohit@gmail.com", "93014 45566", "Jabalpur", "950"],
  ["C106", "SNEHA JOSHI", "sneha.joshi@GMAIL.COM", "98 2701 2345", " indore", "₹3,100"],
  ["", "", "", "", "", ""],
  ["C107", "vikram rao", "vikram@gmail.com", "+91 99260 11223", "Bhopal", "₹1,600"],
  ["C108", "anjali  mishra", "ANJALI.MISHRA@yahoo.com", "8085 123 456", "SATNA", "2,050"],
  ["C108", "anjali  mishra", "ANJALI.MISHRA@yahoo.com", "8085 123 456", "SATNA", "2,050"],
];
const DATASET_ORDERS = [
  ["Order ID", "Customer", "City", "Product", "Qty", "Amount", "Status"],
  [1001, "Rahul Verma", "Indore", "Laptop", 1, 52000, "Delivered"],
  [1002, "Priya Sharma", "Bhopal", "Mouse", 3, 1200, "Pending"],
  [1003, "Amit Patel", "Indore", "Keyboard", 2, 3400, "Delivered"],
  [1004, "Neha Singh", "Satna", "Monitor", 1, 11500, "Cancelled"],
  [1005, "Rohit Yadav", "Jabalpur", "Laptop", 1, 48000, "Pending"],
  [1006, "Sneha Joshi", "Indore", "Mouse", 5, 3000, "Delivered"],
  [1007, "Vikram Rao", "Bhopal", "Printer", 1, 8900, "Delivered"],
  [1008, "Anjali Mishra", "Satna", "Keyboard", 4, 6800, "Pending"],
  [1009, "Rahul Verma", "Indore", "Monitor", 2, 23000, "Delivered"],
  [1010, "Kavya Pandey", "Satna", "Mouse", 2, 1900, "Cancelled"],
  [1011, "Rohan Dubey", "Bhopal", "Laptop", 1, 55000, "Delivered"],
  [1012, "Pooja Gupta", "Indore", "Printer", 2, 17800, "Pending"],
  [1013, "Manish Soni", "Jabalpur", "Keyboard", 1, 1700, "Delivered"],
  [1014, "Ritu Agrawal", "Bhopal", "Monitor", 3, 34500, "Pending"],
  [1015, "Sandeep Kushwaha", "Rewa", "Mouse", 6, 3600, "Delivered"],
  [1016, "Divya Chouhan", "Indore", "Laptop", 2, 99000, "Delivered"],
  [1017, "Nitin Saxena", "Bhopal", "Mouse", 1, 600, "Cancelled"],
  [1018, "Isha Patel", "Satna", "Printer", 1, 8900, "Pending"],
  [1019, "Karan Mehra", "Jabalpur", "Keyboard", 3, 5100, "Delivered"],
  [1020, "Swati Dwivedi", "Indore", "Monitor", 1, 11500, "Pending"],
];
actions["ds-cust"] = () => loadDataset(DATASET_MESSY_CUSTOMERS);
actions["ds-ord"] = () => loadDataset(DATASET_ORDERS);
/* actions */
function setZoom(z, quiet) {
  z = Math.max(0.25, Math.min(4, Math.round(z * 100) / 100));
  if (isEditing) commitEdit(0, 0);
  const k = z / zoomLevel;
  zoomLevel = z;
  const r = document.documentElement.style,
    co = matchMedia("(pointer:coarse)").matches;
  r.setProperty("--rh", Math.round((co ? 32 : 22) * z) + "px");
  r.setProperty("--fs", Math.round((co ? 15 : 13) * z) + "px");
  r.setProperty("--z", z);
  applyColumnWidths();
  renderGrid();
  gridScroller.scrollLeft *= k; // keep looking at the same part of the sheet
  gridScroller.scrollTop *= k;
  qs("#zmv").textContent = Math.round(z * 100) + "%";
  if (!quiet) showToast("Zoom " + Math.round(z * 100) + "%");
}
actions.zoomin = () => setZoom(ZOOM_STEPS.find((x) => x > zoomLevel + 0.001) || 4);
actions.zoomout = () => setZoom([...ZOOM_STEPS].reverse().find((x) => x < zoomLevel - 0.001) || 0.25);
actions.zoomreset = () => setZoom(1);
/* Ctrl + mouse wheel (and a trackpad pinch) zoom the sheet instead of the whole page. */
let zoomWheelTarget = 0,
  zoomWheelFrame = 0;
gridScroller.addEventListener(
  "wheel",
  (e) => {
    if (!(e.ctrlKey || e.metaKey)) return;
    e.preventDefault();
    zoomWheelTarget = (zoomWheelFrame ? zoomWheelTarget : zoomLevel) * (e.deltaY < 0 ? 1.1 : 1 / 1.1);
    if (!zoomWheelFrame)
      zoomWheelFrame = requestAnimationFrame(() => {
        zoomWheelFrame = 0;
        setZoom(zoomWheelTarget, true);
      });
  },
  { passive: false },
);
const FUNCTION_CATEGORIES = {
  Math: ["SUM", "AVERAGE", "MIN", "MAX", "COUNT", "COUNTA", "ROUND", "ABS"],
  Logical: ["IF", "IFERROR", "AND", "OR", "NOT"],
  Lookup: ["VLOOKUP", "XLOOKUP"],
  "Conditional math": ["SUMIF", "COUNTIF", "AVERAGEIF"],
  Text: ["LEFT", "RIGHT", "MID", "LEN", "TRIM", "UPPER", "LOWER", "CONCAT"],
};
for (const k of Object.values(FUNCTION_CATEGORIES).flat())
  actions["fn-" + k] = () => {
    const c = rawValue(selection.ar, selection.ac);
    startEdit((c[0] === "=" ? c : "=") + k + "(", true);
  };
Object.assign(actions, {
  csvx: downloadCsv,
  csvi: () => cin.click(),
  print: () => window.print(),
  s: () => toggleFormat("s"),
  u: () => toggleFormat("u"),
  fz0: () => {
    activeSheet().frz = "";
    renderGrid();
    saveWorkbook();
  },
  fz1: () => {
    activeSheet().frz = "r";
    renderGrid();
    saveWorkbook();
  },
  fz2: () => {
    activeSheet().frz = "c";
    renderGrid();
    saveWorkbook();
  },
  fz3: () => {
    activeSheet().frz = "rc";
    renderGrid();
    saveWorkbook();
  },
  "th-l": () => {
    document.documentElement.dataset.theme = "light";
    try {
      localStorage.setItem("lw-theme", "light");
    } catch (e) {}
  },
  "th-d": () => {
    document.documentElement.dataset.theme = "dark";
    try {
      localStorage.setItem("lw-theme", "dark");
    } catch (e) {}
  },
  "nf-gen": () =>
    applyFormat((o) => {
      o.n = "";
      delete o.dp;
    }),
  "nf-n2": () =>
    applyFormat((o) => {
      o.n = "n2";
    }),
  "nf-pct": () =>
    applyFormat((o) => {
      o.n = "pct";
    }),
  "nf-cur": () =>
    applyFormat((o) => {
      o.n = "cur";
      delete o.dp;
    }),
  "nf-curr": () =>
    applyFormat((o) => {
      o.n = "cur";
      o.dp = 0;
    }),
  "nf-date": () =>
    applyFormat((o) => {
      o.n = "date";
    }),
  clrf: () =>
    applyFormat((o) => {
      for (const k in o) delete o[k];
    }),
  alt: () =>
    addConditionalRule({
      rng: conditionalRange(),
      op: "alt",
      bg: "#e8f0fe",
    }),
  cb: () =>
    applyFormat((o, k) => {
      o.cb = 1;
      if (!/^(true|false)$/i.test(activeSheet().d[k] || "")) activeSheet().d[k] = "FALSE";
    }),
  dd: openDropdownDialog,
  dv: openValidationDialog,
  flt: () => {
    activeSheet().fon = true;
    renderGrid();
    saveWorkbook();
    showToast("Filter on. Tap ▾ in a header cell.");
  },
  flx: () => {
    activeSheet().flt = {};
    activeSheet().fon = false;
    renderGrid();
    saveWorkbook();
  },
  sort: () => sortRowRange(2, lastDataRow(), 0, NUM_COLS - 1, selection.ac, 1),
  "sort-d": () => sortRowRange(2, lastDataRow(), 0, NUM_COLS - 1, selection.ac, -1),
  "sortr-a": () => {
    const b = selectionRect();
    sortRowRange(b.r1, b.r2, b.c1, b.c2, b.c1, 1);
  },
  "sortr-d": () => {
    const b = selectionRect();
    sortRowRange(b.r1, b.r2, b.c1, b.c2, b.c1, -1);
  },
  cstats: showColumnStats,
  split: openSplitDialog,
  rand: () => {
    const b = selectionRect();
    if (b.r1 === b.r2) return;
    pushUndo();
    const rows = [];
    for (let r = b.r1; r <= b.r2; r++) {
      const o = [];
      for (let c = b.c1; c <= b.c2; c++) o.push(rawValue(r, c));
      rows.push(o);
    }
    for (let i = rows.length - 1; i > 0; i--) {
      const j = Math.floor(Math.random() * (i + 1));
      [rows[i], rows[j]] = [rows[j], rows[i]];
    }
    rows.forEach((o, i) =>
      o.forEach((v, j) => {
        const k = cellAddress(b.r1 + i, b.c1 + j);
        if (v !== "") activeSheet().d[k] = v;
        else delete activeSheet().d[k];
      }),
    );
    renderGrid();
    saveWorkbook();
  },
  dedup: () => removeBlankOrDuplicateRows(1),
  blank: () => removeBlankOrDuplicateRows(0),
  trim: () => transformRawValues((v) => v.trim().replace(/\s+/g, " "), "trimmed"),
  tonum: () =>
    transformRawValues((v) => {
      const t = v.replace(/[₹$€£,\s]/g, "");
      return /^-?\d+(\.\d+)?$/.test(t) ? t : v;
    }, "converted to numbers"),
  "case-p": () => transformRawValues(properCase, "changed to Proper Case"),
  "case-u": () => transformRawValues((v) => v.toUpperCase(), "changed to UPPER CASE"),
  "case-l": () => transformRawValues((v) => v.toLowerCase(), "changed to lower case"),
  special: () => transformRawValues((v) => v.replace(/[^\p{L}\p{N}\s.,@\-_+]/gu, ""), "cleaned"),
  ac: () => {
    autocompleteOn = !autocompleteOn;
    showToast("Formula suggestions: " + (autocompleteOn ? "on" : "off"));
  },
  "cf-gt": () => openConditionalDialog("gt"),
  "cf-lt": () => openConditionalDialog("lt"),
  "cf-btw": () => openConditionalDialog("btw"),
  "cf-eq": () => openConditionalDialog("eq"),
  "cf-has": () => openConditionalDialog("has"),
  "cf-dup": () => openConditionalDialog("dup"),
  "cf-top": () => openConditionalDialog("top"),
  "cf-bot": () => openConditionalDialog("bot"),
  "cf-avgp": () =>
    addConditionalRule({
      rng: conditionalRange(),
      op: "avgp",
      bg: "#c6efce",
      c: "#006100",
    }),
  "cf-avgm": () =>
    addConditionalRule({
      rng: conditionalRange(),
      op: "avgm",
      bg: "#ffc7ce",
      c: "#9c0006",
    }),
  "cf-bar": () =>
    addConditionalRule({
      rng: conditionalRange(),
      op: "bar",
      bg: "#63a4ff",
    }),
  "cf-sc1": () =>
    addConditionalRule({
      rng: conditionalRange(),
      op: "scale",
      cols: ["#f8696b", "#ffeb84", "#63be7b"],
    }),
  "cf-sc2": () =>
    addConditionalRule({
      rng: conditionalRange(),
      op: "scale",
      cols: ["#ffffff", "#63be7b"],
    }),
  "cf-ic1": () =>
    addConditionalRule({
      rng: conditionalRange(),
      op: "icon",
      set: "arrows",
    }),
  "cf-ic2": () =>
    addConditionalRule({
      rng: conditionalRange(),
      op: "icon",
      set: "lights",
    }),
  "cf-clr": () => {
    const b = selectionRect();
    pushUndo();
    activeSheet().cf = (activeSheet().cf || []).filter(
      (q) => q.rng.c2 < b.c1 || q.rng.c1 > b.c2 || q.rng.r2 < b.r1 || q.rng.r1 > b.r2,
    );
    renderGrid();
    saveWorkbook();
  },
  "cf-clrall": () => {
    pushUndo();
    activeSheet().cf = [];
    renderGrid();
    saveWorkbook();
  },
  "cf-man": openConditionalManager,
});
[25, 50, 75, 100, 125, 150, 200, 300, 400].forEach((z) => (actions["z" + z] = () => setZoom(z / 100)));
FONT_SIZES.forEach(
  (n) =>
    (actions["fs-" + n] = () =>
      applyFormat((o) => {
        o.fs = n;
      })),
);
const MENU_SEPARATOR = "-",
  dis = (l) => [l, null];
const MENU_BAR = {
  File: [
    ["Import CSV", "csvi"],
    ["Download CSV", "csvx"],
    ["Print", "print"],
    MENU_SEPARATOR,
    [
      "Practice data",
      [
        ["Employee data", "ds-emp"],
        ["HR data (20 rows)", "ds-hr"],
        ["Sales data", "ds-sales"],
        ["Data cleaning: messy customers", "ds-cust"],
        ["Filter & formatting: orders", "ds-ord"],
      ],
    ],
    MENU_SEPARATOR,
    ["New sheet", "newsheet"],
    ["Reset workbook", "reset"],
  ],
  Edit: [
    ["Undo", "undo", "Ctrl+Z"],
    ["Redo", "redo", "Ctrl+Y"],
    MENU_SEPARATOR,
    ["Cut", "cut", "Ctrl+X"],
    ["Copy", "copy", "Ctrl+C"],
    ["Paste", "paste", "Ctrl+V"],
    MENU_SEPARATOR,
    ["Delete values", "clear", "Del"],
    MENU_SEPARATOR,
    ["Find", "find", "Ctrl+F"],
    ["Find and replace", "repl", "Ctrl+H"],
  ],
  View: [
    ["Show gridlines", "grid"],
    [
      "Freeze",
      [
        ["No rows / columns", "fz0"],
        ["1 row", "fz1"],
        ["1 column", "fz2"],
        ["1 row + 1 column", "fz3"],
      ],
    ],
    ["Zoom", [25, 50, 75, 100, 125, 150, 200, 300, 400].map((z) => [z + "%", "z" + z])],
  ],
  Insert: [
    [
      "Rows",
      [
        ["Row(s) above", "insra"],
        ["Row(s) below", "insrb"],
      ],
    ],
    [
      "Columns",
      [
        ["Column(s) left", "inscl"],
        ["Column(s) right", "inscr"],
      ],
    ],
    ["Sheet", "newsheet"],
    MENU_SEPARATOR,
    ["Function", Object.entries(FUNCTION_CATEGORIES).map(([c, l]) => [c, l.map((x) => [x, "fn-" + x])])],
    MENU_SEPARATOR,
    ["Checkbox", "cb"],
    ["Dropdown", "dd"],
    MENU_SEPARATOR,
    dis("Chart"),
    dis("Pivot table"),
    dis("Image"),
    dis("Drawing"),
  ],
  Format: [
    [
      "Theme",
      [
        ["Light", "th-l"],
        ["Dark", "th-d"],
      ],
    ],
    [
      "Number",
      [
        ["Automatic", "nf-gen"],
        ["Number (1,000.00)", "nf-n2"],
        ["Percent", "nf-pct"],
        ["Currency (₹)", "nf-cur"],
        ["Currency rounded (₹)", "nf-curr"],
        ["Date", "nf-date"],
      ],
    ],
    [
      "Text",
      [
        ["Bold", "b", "Ctrl+B"],
        ["Italic", "i", "Ctrl+I"],
        ["Underline", "u", "Ctrl+U"],
        ["Strikethrough", "s"],
      ],
    ],
    [
      "Alignment",
      [
        ["Left", "al-left"],
        ["Center", "al-center"],
        ["Right", "al-right"],
      ],
    ],
    ["Font size", [...FONT_SIZES.map((n) => ["" + n, "fs-" + n]), ["Custom size…", "fs-custom"]]],
    dis("Merge cells"),
    MENU_SEPARATOR,
    [
      "Conditional formatting",
      [
        [
          "Highlight cells rules",
          [
            ["Greater than…", "cf-gt"],
            ["Less than…", "cf-lt"],
            ["Between…", "cf-btw"],
            ["Equal to…", "cf-eq"],
            ["Text that contains…", "cf-has"],
            ["Duplicate values…", "cf-dup"],
          ],
        ],
        [
          "Top / Bottom rules",
          [
            ["Top 10 items…", "cf-top"],
            ["Bottom 10 items…", "cf-bot"],
            ["Above average", "cf-avgp"],
            ["Below average", "cf-avgm"],
          ],
        ],
        ["Data bars", "cf-bar"],
        [
          "Color scales",
          [
            ["Green – Yellow – Red", "cf-sc1"],
            ["White – Green", "cf-sc2"],
          ],
        ],
        [
          "Icon sets",
          [
            ["3 arrows", "cf-ic1"],
            ["3 traffic lights", "cf-ic2"],
          ],
        ],
        MENU_SEPARATOR,
        ["Clear rules from selected cells", "cf-clr"],
        ["Clear rules from entire sheet", "cf-clrall"],
        ["Manage rules…", "cf-man"],
      ],
    ],
    ["Alternating colors", "alt"],
    MENU_SEPARATOR,
    ["Clear formatting", "clrf"],
  ],
  Data: [
    [
      "Sort sheet",
      [
        ["By selected column, A→Z", "sort"],
        ["By selected column, Z→A", "sort-d"],
      ],
    ],
    [
      "Sort range",
      [
        ["A→Z (first column)", "sortr-a"],
        ["Z→A (first column)", "sortr-d"],
      ],
    ],
    MENU_SEPARATOR,
    ["Create a filter", "flt"],
    ["Remove filter", "flx"],
    MENU_SEPARATOR,
    ["Column stats", "cstats"],
    ["Data validation", "dv"],
    [
      "Data cleanup",
      [
        ["Remove duplicates", "dedup"],
        ["Trim whitespace", "trim"],
        ["Remove blank rows", "blank"],
        ["Convert text to numbers", "tonum"],
        [
          "Change case",
          [
            ["Proper Case", "case-p"],
            ["UPPER CASE", "case-u"],
            ["lower case", "case-l"],
          ],
        ],
        ["Remove special characters", "special"],
      ],
    ],
    ["Split text to columns", "split"],
    ["Randomize range", "rand"],
    dis("Flash Fill (Ctrl+E)"),
    dis("Named ranges"),
  ],
  Tools: [
    ["Autocomplete (formula suggestions)", "ac"],
    ["Keyboard shortcuts", "help", "F1"],
  ],
  Help: [["Keyboard shortcuts", "help", "F1"]],
  Extensions: [dis("Add-ons are not available in this practice sheet")],
};
function menuHtml(items, d) {
  return items
    .map((it) => {
      if (it === "-") return "<hr>";
      const [l, a, k] = it,
        pad = `style="padding-left:${16 + d * 14}px"`;
      if (Array.isArray(a))
        return `<button data-mt ${pad}><span>${l}</span><kbd>▸</kbd></button><div hidden>${menuHtml(a, d + 1)}</div>`;
      if (a === null) return `<button disabled ${pad}><span>${l}</span><kbd>soon</kbd></button>`;
      return `<button data-a="${a}" class="${/^del/.test(a) ? "dng" : ""}" ${pad}><span>${l}</span><kbd>${k || ""}</kbd></button>`;
    })
    .join("");
}
let menuOpenedAt = 0;
function openMenu(items, x, y, name) {
  closeMenu();
  menuOpenedAt = Date.now();
  const m = document.createElement("div");
  m.id = "cm";
  if (name) m.dataset.m = name;
  m.innerHTML = menuHtml(items, 0);
  document.body.appendChild(m);
  m.style.left = Math.max(4, Math.min(x, innerWidth - m.offsetWidth - 4)) + "px";
  m.style.top = Math.max(4, Math.min(y, innerHeight - m.offsetHeight - 4)) + "px";
}
qs("#mb").innerHTML = Object.keys(MENU_BAR)
  .map((k) => `<button data-mn="${k}" role="menuitem">${k}</button>`)
  .join("");
let mnWas = "";
document.addEventListener(
  "pointerdown",
  () => {
    const c = qs("#cm");
    mnWas = (c && c.dataset.m) || "";
  },
  true,
);
document.addEventListener("click", (e) => {
  const b = e.target.closest("[data-mn]");
  if (b) {
    if (mnWas === b.dataset.mn) return;
    const r = b.getBoundingClientRect();
    openMenu(MENU_BAR[b.dataset.mn], r.left, r.bottom, b.dataset.mn);
    return;
  }
  const t = e.target.closest("[data-mt]");
  if (t) t.nextElementSibling.hidden = !t.nextElementSibling.hidden;
});
