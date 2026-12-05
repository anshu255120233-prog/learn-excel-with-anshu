/**
 * simulator-extras.js
 * More Excel features: merge cells, borders, Format as Table, the Text to Columns wizard,
 * Paste Special, Fill Down and Right, hide rows and columns, and extra worksheet functions.
 *
 * Learn Excel with Anshu: Practical Simulator. Load order is set in simulator.html;
 * these are plain scripts that share one global scope.
 */

let lastClickedButton = null;
document.addEventListener(
  "click",
  (e) => {
    lastClickedButton = e.target.closest("button");
  },
  true,
);
const menuAtButton = (items) => {
  const r = lastClickedButton
    ? lastClickedButton.getBoundingClientRect()
    : {
        left: 20,
        bottom: 120,
      };
  openMenu(items, r.left, r.bottom);
};
function adjustMerges(m, axis, at, n) {
  const k = axis === "r" ? ["r1", "r2"] : ["c1", "c2"],
    o = [],
    A0 = axis === "r" ? at : at - 1;
  for (const q of m) {
    let a = q[k[0]],
      b = q[k[1]];
    const z = {
      ...q,
    };
    if (n > 0) {
      if (a >= A0) a += n;
      if (b >= A0) b += n;
    } else {
      const d = -n,
        e = A0 + d - 1;
      if (a >= A0 && b <= e) continue;
      a = a < A0 ? a : a > e ? a - d : A0;
      b = b < A0 ? b : b > e ? b - d : A0 - 1;
    }
    z[k[0]] = a;
    z[k[1]] = b;
    if (z.r1 === z.r2 && z.c1 === z.c2) continue;
    o.push(z);
  }
  return o;
}
function applyMergeToCell(td, sh, r, c) {
  td.colSpan = 1;
  td.rowSpan = 1;
  let hid = (sh.hc || {})[c];
  const m = (sh.mg || []).find((q) => r >= q.r1 && r <= q.r2 && c >= q.c1 && c <= q.c2);
  if (m) {
    if (m.r1 === r && m.c1 === c) {
      td.colSpan = m.c2 - m.c1 + 1;
      td.rowSpan = m.r2 - m.r1 + 1;
    } else hid = true;
  }
  td.style.display = hid ? "none" : "";
}
function updateHeaderVisibility(sh) {
  const hc = sh.hc || {};
  for (let c = 0; c < NUM_COLS; c++) gridTable.rows[0].cells[c + 1].style.display = hc[c] ? "none" : "";
}
function borderStyle(f) {
  if (!f || !f.bd) return "";
  let s = "";
  for (const [k, n] of [
    ["t", "top"],
    ["r", "right"],
    ["b", "bottom"],
    ["l", "left"],
  ])
    if (f.bd[k]) s += `border-${n}:${f.bd[k]}px solid #202124;`;
  return s;
}
function setBorders(kind) {
  const b = selectionRect();
  pushUndo();
  for (let r = b.r1; r <= b.r2; r++)
    for (let c = b.c1; c <= b.c2; c++) {
      const o = formatFor(cellAddress(r, c));
      let d = o.bd || {};
      const T = r === b.r1,
        B = r === b.r2,
        Lf = c === b.c1,
        Rt = c === b.c2,
        w = kind === "thick" ? 2 : 1;
      if (kind === "none") d = {};
      else if (kind === "all")
        d = {
          t: 1,
          r: 1,
          b: 1,
          l: 1,
        };
      else if (kind === "outside" || kind === "thick") {
        if (T) d.t = w;
        if (B) d.b = w;
        if (Lf) d.l = w;
        if (Rt) d.r = w;
      } else if (kind === "top") {
        if (T) d.t = 1;
      } else if (kind === "bottom") {
        if (B) d.b = 1;
      } else if (kind === "left") {
        if (Lf) d.l = 1;
      } else if (kind === "right") {
        if (Rt) d.r = 1;
      } else if (kind === "thickb") {
        if (B) d.b = 2;
      }
      if (Object.keys(d).length) o.bd = d;
      else delete o.bd;
    }
  renderGrid();
  saveWorkbook();
}
function mergeSelection(mode) {
  const b = selectionRect();
  if (b.r1 === b.r2 && b.c1 === b.c2) return showToast("Select more than one cell to merge");
  pushUndo();
  const sh = activeSheet();
  sh.mg = (sh.mg || []).filter((q) => q.r2 < b.r1 || q.r1 > b.r2 || q.c2 < b.c1 || q.c1 > b.c2);
  const rows =
    mode === "across"
      ? Array.from(
          {
            length: b.r2 - b.r1 + 1,
          },
          (_, i) => [b.r1 + i, b.r1 + i],
        )
      : [[b.r1, b.r2]];
  for (const [r1, r2] of rows) {
    sh.mg.push({
      r1,
      r2,
      c1: b.c1,
      c2: b.c2,
    });
    for (let r = r1; r <= r2; r++)
      for (let c = b.c1; c <= b.c2; c++) if (!(r === r1 && c === b.c1)) delete sh.d[cellAddress(r, c)];
    if (mode === "center") formatFor(cellAddress(r1, b.c1)).al = "center";
  }
  renderGrid();
  saveWorkbook();
  showToast("Merged. Only the top-left value is kept.", "Undo", undo);
}
function unmerge() {
  const b = selectionRect();
  pushUndo();
  activeSheet().mg = (activeSheet().mg || []).filter(
    (q) => q.r2 < b.r1 || q.r1 > b.r2 || q.c2 < b.c1 || q.c1 > b.c2,
  );
  renderGrid();
  saveWorkbook();
}
const TABLE_STYLES = {
  green: ["#1d6f42", "#e3f3ea"],
  blue: ["#1a73e8", "#e8f0fe"],
  orange: ["#e8710a", "#fef0e0"],
  gray: ["#5f6368", "#f1f3f4"],
};
function formatAsTable(n) {
  const [h, band] = TABLE_STYLES[n],
    b = selectionRect(),
    one = b.c1 === b.c2 && b.r1 === b.r2,
    G = one
      ? {
          c1: 0,
          c2: dataRegion().c2,
          r1: 1,
          r2: lastDataRow(),
        }
      : b;
  pushUndo();
  for (let c = G.c1; c <= G.c2; c++) {
    const o = formatFor(cellAddress(G.r1, c));
    o.bg = h;
    o.c = "#ffffff";
    o.b = 1;
  }
  for (let r = G.r1; r <= G.r2; r++)
    for (let c = G.c1; c <= G.c2; c++)
      formatFor(cellAddress(r, c)).bd = {
        t: 1,
        r: 1,
        b: 1,
        l: 1,
      };
  (activeSheet().cf = activeSheet().cf || []).push({
    rng: {
      c1: G.c1,
      c2: G.c2,
      r1: G.r1 + 1,
      r2: G.r2,
    },
    op: "alt",
    bg: band,
  });
  if (G.r1 === 1) activeSheet().fon = true;
  renderGrid();
  saveWorkbook();
  showToast("Table style applied" + (G.r1 === 1 ? " with filter buttons" : ""));
}
/* Text to Columns wizard (3 steps, like Excel) */
let textToColumns = null;
function splitLine(s, t) {
  if (t.type === "f") {
    const p = t.brk
        .split(/[ ,]+/)
        .map(Number)
        .filter((n) => n > 0)
        .sort((a, b) => a - b),
      o = [];
    let a = 0;
    for (const x of p) {
      o.push(s.slice(a, x));
      a = x;
    }
    o.push(s.slice(a));
    return o;
  }
  const ds = [t.tab && "\t", t.semi && ";", t.comma && ",", t.space && " ", t.oth && t.other].filter(Boolean),
    o = [];
  let f = "",
    q = false;
  for (let i = 0; i < s.length; i++) {
    const ch = s[i];
    if (t.q && ch === t.q) {
      if (q && s[i + 1] === t.q) {
        f += ch;
        i++;
      } else q = !q;
      continue;
    }
    const d = !q && ds.find((x) => s.startsWith(x, i));
    if (d) {
      o.push(f);
      f = "";
      i += d.length - 1;
      if (t.cons) {
        let k;
        while ((k = ds.find((x) => s.startsWith(x, i + 1)))) i += k.length;
      }
    } else f += ch;
  }
  o.push(f);
  return o;
}
function openTextToColumns() {
  const b = selectionRect(),
    one = b.c1 === b.c2 && b.r1 === b.r2,
    r1 = one ? 1 : b.r1,
    r2 = one ? lastDataRow() : b.r2,
    lines = [];
  for (let r = r1; r <= r2; r++) lines.push(rawValue(r, b.c1));
  const f = lines.find((x) => x) || "";
  textToColumns = {
    c: b.c1,
    r1,
    lines,
    type: "d",
    tab: /\t/.test(f) ? 1 : 0,
    semi: !/,/.test(f) && /;/.test(f) ? 1 : 0,
    comma: /,/.test(f) ? 1 : 0,
    space: 0,
    other: "",
    oth: 0,
    cons: 0,
    q: '"',
    brk: "",
    trim: 0,
    dest: cellAddress(r1, b.c1),
    step: 1,
  };
  showWizardStep();
}
function updateWizardPreview() {
  const t = textToColumns,
    pv = t.lines.slice(0, 8).map((l) => splitLine(l, t)),
    n = Math.max(1, ...pv.map((r) => r.length));
  qs("#ttv").innerHTML = `<div class="sc"><table class="ttt">${pv
    .map(
      (r) =>
        "<tr>" +
        Array.from(
          {
            length: n,
          },
          (_, i) => "<td>" + escapeHtml(t.trim ? (r[i] || "").trim() : r[i] || "") + "</td>",
        ).join("") +
        "</tr>",
    )
    .join("")}</table></div>`;
}
function showWizardStep() {
  const t = textToColumns;
  let b;
  if (t.step === 1)
    b = `<p>${t.lines.length} line(s) in column ${colLetter(t.c)}. Choose the file type that best describes your data:</p><label><input type="radio" name="tt" value="d" ${t.type === "d" ? "checked" : ""} style="width:auto"> <b>Delimited</b> – characters such as commas or tabs separate each field.</label><br><label><input type="radio" name="tt" value="f" ${t.type === "f" ? "checked" : ""} style="width:auto"> <b>Fixed width</b> – fields are aligned in columns with spaces between each field.</label><p>Preview of selected data:</p><pre class="ttp">${t.lines
      .slice(0, 8)
      .map((l, i) => i + 1 + " " + escapeHtml(l.slice(0, 140)))
      .join("\n")}</pre>`;
  else if (t.step === 2)
    b =
      (t.type === "d"
        ? `<div class="row">${[
            ["tab", "Tab"],
            ["semi", "Semicolon"],
            ["comma", "Comma"],
            ["space", "Space"],
          ]
            .map(
              ([k, l]) =>
                `<label><input type="checkbox" data-tt="${k}" ${t[k] ? "checked" : ""} style="width:auto"> ${l}</label>`,
            )
            .join(
              "",
            )}<label><input type="checkbox" data-tt="oth" ${t.oth ? "checked" : ""} style="width:auto"> Other <input data-tto value="${escapeHtml(t.other)}" style="width:54px"></label></div><label><input type="checkbox" data-tt="cons" ${t.cons ? "checked" : ""} style="width:auto"> Treat consecutive delimiters as one</label><br><label>Text qualifier <select data-ttq><option ${t.q === '"' ? "selected" : ""}>"</option><option ${t.q === "'" ? "selected" : ""}>'</option><option value="" ${!t.q ? "selected" : ""}>{none}</option></select></label>`
        : `<label>Break positions (character numbers, e.g. 8, 25, 40)<input data-ttb value="${escapeHtml(t.brk)}"></label>`) +
      "<p>Data preview:</p><div id='ttv'></div>";
  else
    b = `<label>Destination <input data-ttd value="${escapeHtml(t.dest)}"></label><label><input type="checkbox" data-tt="trim" ${t.trim ? "checked" : ""} style="width:auto"> Trim spaces around each value</label><p>Result preview:</p><div id='ttv'></div>`;
  const d = openDialog(`Convert Text to Columns Wizard – Step ${t.step} of 3`, b, null);
  const row = d.querySelector(".box > .row");
  row.innerHTML = `<button id="tcx">Cancel</button><button id="tcb" ${t.step < 2 ? "disabled" : ""}>‹ Back</button><button id="tcn" ${t.step > 2 ? "disabled" : ""}>Next ›</button><button class="p" id="tcf">Finish</button>`;
  qs("#tcx").onclick = closeDialog;
  qs("#tcb").onclick = () => {
    t.step--;
    showWizardStep();
  };
  qs("#tcn").onclick = () => {
    t.step++;
    showWizardStep();
  };
  qs("#tcf").onclick = finishTextToColumns;
  d.querySelectorAll('[name="tt"]').forEach((x) => (x.onchange = () => (t.type = x.value)));
  d.querySelectorAll("[data-tt]").forEach(
    (x) =>
      (x.onchange = () => {
        t[x.dataset.tt] = x.checked ? 1 : 0;
        updateWizardPreview();
      }),
  );
  const o = d.querySelector("[data-tto]");
  if (o)
    o.oninput = () => {
      t.other = o.value;
      t.oth = o.value ? 1 : 0;
      updateWizardPreview();
    };
  const q = d.querySelector("[data-ttq]");
  if (q)
    q.onchange = () => {
      t.q = q.value;
      updateWizardPreview();
    };
  const bk = d.querySelector("[data-ttb]");
  if (bk)
    bk.oninput = () => {
      t.brk = bk.value;
      updateWizardPreview();
    };
  const ds = d.querySelector("[data-ttd]");
  if (ds) ds.oninput = () => (t.dest = ds.value);
  if (qs("#ttv")) updateWizardPreview();
}
function finishTextToColumns() {
  const t = textToColumns,
    d = parseRange(t.dest);
  if (!d) return showToast("Enter a destination like A1");
  pushUndo();
  let lost = 0;
  t.lines.forEach((l, i) =>
    splitLine(l, t).forEach((p, j) => {
      const r = d.r1 + i,
        c = d.c1 + j;
      if (r > NUM_ROWS || c >= NUM_COLS) {
        lost++;
        return;
      }
      if (!l) return;
      const v = t.trim ? p.trim() : p;
      if (v === "") delete activeSheet().d[cellAddress(r, c)];
      else activeSheet().d[cellAddress(r, c)] = v;
    }),
  );
  closeDialog();
  renderGrid();
  saveWorkbook();
  showToast(
    "Text split into columns" + (lost ? ` (${lost} part(s) did not fit in A1:Z${NUM_ROWS})` : ""),
    "Undo",
    undo,
  );
}
/* paste special, fill, go to, widths, hide */
function pasteSpecial(mode) {
  if (!copiedCells) return showToast("Copy cells first");
  pushUndo();
  const r0 = selection.r1,
    c0 = selection.c1,
    tp = mode === "t";
  copiedCells.rows.forEach((w, i) =>
    w.forEach((cell, j) => {
      const sr = copiedCells.r0 + i,
        sc = copiedCells.c0 + j,
        r = tp ? r0 + j : r0 + i,
        c = tp ? c0 + i : c0 + j;
      if (r > NUM_ROWS || c >= NUM_COLS) return;
      const k = cellAddress(r, c);
      if (mode === "fmt") {
        if (cell[1])
          activeSheet().f[k] = {
            ...cell[1],
          };
        else delete activeSheet().f[k];
        return;
      }
      let v = cell[0];
      if (v[0] === "=") {
        if (mode === "v" || tp) {
          const x = safeCellValue(sr, sc);
          v = typeof x === "boolean" ? (x ? "TRUE" : "FALSE") : String(x);
        } else v = shiftRelativeRefs(v, r - sr, c - sc);
      }
      if (v === "") delete activeSheet().d[k];
      else activeSheet().d[k] = v;
      if (tp && cell[1])
        activeSheet().f[k] = {
          ...cell[1],
        };
    }),
  );
  renderGrid();
  saveWorkbook();
}
function fillSelection(dir) {
  const b = selectionRect();
  let src, len;
  if (dir === "d") {
    if (b.r1 === b.r2) {
      if (b.r1 < 2) return;
      src = {
        r1: b.r1 - 1,
        r2: b.r1 - 1,
        c1: b.c1,
        c2: b.c2,
      };
      len = 1;
    } else {
      src = {
        r1: b.r1,
        r2: b.r1,
        c1: b.c1,
        c2: b.c2,
      };
      len = b.r2 - b.r1;
    }
  } else {
    if (b.c1 === b.c2) {
      if (b.c1 < 1) return;
      src = {
        r1: b.r1,
        r2: b.r2,
        c1: b.c1 - 1,
        c2: b.c1 - 1,
      };
      len = 1;
    } else {
      src = {
        r1: b.r1,
        r2: b.r2,
        c1: b.c1,
        c2: b.c1,
      };
      len = b.c2 - b.c1;
    }
  }
  pushUndo();
  fillCells(src, dir, len, "copy");
  renderGrid();
  saveWorkbook();
}
Object.assign(actions, {
  ttc: openTextToColumns,
  "m-merge": () => menuAtButton(MMG),
  "m-bd": () => menuAtButton(MBD),
  "m-tb": () => menuAtButton(MTB),
  "m-hide": () => menuAtButton(MHD),
  "mg-all": () => mergeSelection("all"),
  "mg-c": () => mergeSelection("center"),
  "mg-x": () => mergeSelection("across"),
  "mg-u": unmerge,
  "ps-v": () => pasteSpecial("v"),
  "ps-f": () => pasteSpecial("f"),
  "ps-fmt": () => pasteSpecial("fmt"),
  "ps-t": () => pasteSpecial("t"),
  fdown: () => fillSelection("d"),
  fright: () => fillSelection("r"),
  "clr-all": () => {
    const b = selectionRect();
    pushUndo();
    for (let r = b.r1; r <= b.r2; r++)
      for (let c = b.c1; c <= b.c2; c++) {
        delete activeSheet().d[cellAddress(r, c)];
        delete activeSheet().f[cellAddress(r, c)];
      }
    renderGrid();
    saveWorkbook();
  },
  "clr-fmt": () =>
    applyFormat((o) => {
      for (const k in o) delete o[k];
    }),
  goto: () =>
    openDialog(
      "Go To",
      '<input id="gt" placeholder="e.g. D15 or B2:F9">',
      () => {
        const q = parseRange(qs("#gt").value);
        if (!q) return dialogError("Enter a cell like D15");
        selectRange(q.r1, q.c1, q.r2, q.c2);
        scrollCellIntoView(q.r1, q.c1);
      },
      "Go",
    ),
  cw: () =>
    openDialog(
      "Column width (pixels)",
      `<input id="cwv" value="${Math.round(columnWidth(selection.c1) / zoomLevel) || 96}">`,
      () => {
        const v = +qs("#cwv").value;
        if (!(v >= 20 && v <= 600)) return dialogError("Use a width from 20 to 600.");
        pushUndo();
        const w = (activeSheet().w = activeSheet().w || {});
        for (let c = selection.c1; c <= selection.c2; c++) w[c] = v;
        applyColumnWidths();
        saveWorkbook();
      },
      "Set",
    ),
  af: () => {
    pushUndo();
    const w = (activeSheet().w = activeSheet().w || {});
    for (let c = selection.c1; c <= selection.c2; c++) {
      let m = 3;
      for (let r = 1; r <= NUM_ROWS; r++) m = Math.max(m, displayText(cellAddress(r, c))[0].length);
      w[c] = Math.min(400, Math.max(48, m * 8 + 18));
    }
    applyColumnWidths();
    saveWorkbook();
  },
  hider: () => {
    pushUndo();
    const h = (activeSheet().hr = activeSheet().hr || {});
    for (const [a, b] of rowSpans()) for (let r = a; r <= b; r++) h[r] = 1;
    renderGrid();
    saveWorkbook();
  },
  hidec: () => {
    pushUndo();
    const h = (activeSheet().hc = activeSheet().hc || {});
    for (const [a, b] of colSpans()) for (let c = a; c <= b; c++) h[c] = 1;
    applyColumnWidths();
    renderGrid();
    saveWorkbook();
  },
  unhr: () => {
    pushUndo();
    activeSheet().hr = {};
    renderGrid();
    saveWorkbook();
  },
  unhc: () => {
    pushUndo();
    activeSheet().hc = {};
    applyColumnWidths();
    renderGrid();
    saveWorkbook();
  },
  deltsh: () => actions.delsheet(),
});
for (const k of Object.keys(TABLE_STYLES)) actions["tb-" + k] = () => formatAsTable(k);
for (const k of ["all", "outside", "thick", "top", "bottom", "left", "right", "none", "thickb"])
  actions["bd-" + k] = () => setBorders(k);
const MMG = [
    ["Merge all", "mg-all"],
    ["Merge & center", "mg-c"],
    ["Merge across (each row)", "mg-x"],
    ["Unmerge", "mg-u"],
  ],
  MBD = [
    ["All borders", "bd-all"],
    ["Outside borders", "bd-outside"],
    ["Thick outside border", "bd-thick"],
    ["Top border", "bd-top"],
    ["Bottom border", "bd-bottom"],
    ["Thick bottom border", "bd-thickb"],
    ["Left border", "bd-left"],
    ["Right border", "bd-right"],
    ["No border", "bd-none"],
  ],
  MTB = [
    ["Green", "tb-green"],
    ["Blue", "tb-blue"],
    ["Orange", "tb-orange"],
    ["Gray", "tb-gray"],
  ],
  MHD = [
    ["Hide row(s)", "hider"],
    ["Hide column(s)", "hidec"],
    ["Unhide all rows", "unhr"],
    ["Unhide all columns", "unhc"],
  ];
/* more functions */
const mAll = (p) => {
    const R = [];
    for (let i = 0; i < p.length; i += 2) R.push([flatten(p[i]), criteriaTest(p[i + 1])]);
    return R[0][0].map((_, j) => R.every(([r, f]) => f(r[j])));
  },
  toExcelSerial = (d) => Math.floor(d.getTime() / 864e5 - d.getTimezoneOffset() / 1440) + 25569,
  fromS = (n) => new Date(Math.round((toNumber(n) - 25569) * 864e5) + new Date().getTimezoneOffset() * 6e4);
Object.assign(FUNCTIONS, {
  SUMIFS: (s, ...p) => {
    const m = mAll(p);
    return sumOf(flatten(s).map((v, i) => (m[i] && typeof v === "number" ? v : 0)));
  },
  COUNTIFS: (...p) => mAll(p).filter(Boolean).length,
  AVERAGEIFS: (s, ...p) => {
    const m = mAll(p),
      S = flatten(s).filter((v, i) => m[i] && typeof v === "number");
    if (!S.length) throw Error("#DIV/0!");
    return sumOf(S) / S.length;
  },
  MEDIAN: (...a) => {
    const n = numbersIn(a).sort((x, y) => x - y),
      m = n.length >> 1;
    if (!n.length) throw Error("#NUM!");
    return n.length % 2 ? n[m] : (n[m - 1] + n[m]) / 2;
  },
  LARGE: (r, k) => {
    const v = numbersIn([r]).sort((a, b) => b - a)[toNumber(k) - 1];
    if (v === undefined) throw Error("#NUM!");
    return v;
  },
  SMALL: (r, k) => {
    const v = numbersIn([r]).sort((a, b) => a - b)[toNumber(k) - 1];
    if (v === undefined) throw Error("#NUM!");
    return v;
  },
  MOD: (a, b) => {
    if (toNumber(b) === 0) throw Error("#DIV/0!");
    return ((toNumber(a) % toNumber(b)) + toNumber(b)) % toNumber(b);
  },
  INT: (x) => Math.floor(toNumber(x)),
  SQRT: (x) => {
    if (toNumber(x) < 0) throw Error("#NUM!");
    return Math.sqrt(toNumber(x));
  },
  POWER: (a, b) => Math.pow(toNumber(a), toNumber(b)),
  ROUNDUP: (x, d = 0) => {
    const m = 10 ** toNumber(d);
    return Math.ceil(toNumber(x) * m) / m;
  },
  ROUNDDOWN: (x, d = 0) => {
    const m = 10 ** toNumber(d);
    return Math.trunc(toNumber(x) * m) / m;
  },
  SUMPRODUCT: (...a) => {
    const A = a.map((x) => flatten(x));
    return sumOf(A[0].map((_, i) => A.reduce((p, r) => p * (typeof r[i] === "number" ? r[i] : 0), 1)));
  },
  COUNTBLANK: (r) => flatten(r).filter((x) => x === "").length,
  ISBLANK: (x) => x === "",
  ISNUMBER: (x) => typeof x === "number",
  ISTEXT: (x) => typeof x === "string" && x !== "",
  PROPER: (s) =>
    String(s)
      .toLowerCase()
      .replace(/(^|[^a-z0-9])([a-z])/g, (m, a, b) => a + b.toUpperCase()),
  SUBSTITUTE: (s, a, b) => String(s).split(String(a)).join(String(b)),
  FIND: (a, s, st = 1) => {
    const i = String(s).indexOf(String(a), toNumber(st) - 1);
    if (i < 0) throw Error("#VALUE!");
    return i + 1;
  },
  SEARCH: (a, s, st = 1) => {
    const i = String(s)
      .toLowerCase()
      .indexOf(String(a).toLowerCase(), toNumber(st) - 1);
    if (i < 0) throw Error("#VALUE!");
    return i + 1;
  },
  TEXTJOIN: (d, ig, ...a) =>
    a
      .flatMap(flatten)
      .filter((x) => !(ig && x === ""))
      .join(String(d)),
  CONCATENATE: (...a) => a.flatMap(flatten).join(""),
  REPT: (s, n) => String(s).repeat(Math.max(0, toNumber(n))),
  VALUE: (s) => {
    const n = +String(s).replace(/[₹$,\s]/g, "");
    if (isNaN(n)) throw Error("#VALUE!");
    return n;
  },
  EXACT: (a, b) => String(a) === String(b),
  TODAY: () => toExcelSerial(new Date()),
  NOW: () => toExcelSerial(new Date()) + (new Date().getHours() * 60 + new Date().getMinutes()) / 1440,
  DATE: (y, m, d) => toExcelSerial(new Date(toNumber(y), toNumber(m) - 1, toNumber(d))),
  YEAR: (n) => fromS(n).getFullYear(),
  MONTH: (n) => fromS(n).getMonth() + 1,
  DAY: (n) => fromS(n).getDate(),
  INDEX: (r, i, j = 1) => {
    const A = Array.isArray(r) ? r : [[r]];
    const row = A[toNumber(i) - 1];
    if (!row) throw Error("#REF!");
    const v = A.length === 1 && A[0].length > 1 && j === 1 ? A[0][toNumber(i) - 1] : row[toNumber(j) - 1];
    if (v === undefined) throw Error("#REF!");
    return v;
  },
  MATCH: (v, r, t = 1) => {
    const a = flatten(r);
    let i;
    if (t === 0 || t === false) i = a.findIndex((x) => equalsIgnoreCase(x, v));
    else {
      i = -1;
      for (let k = 0; k < a.length; k++) if (a[k] <= v) i = k;
    }
    if (i < 0) throw Error("#N/A");
    return i + 1;
  },
  CHOOSE: (i, ...a) => {
    const v = a[toNumber(i) - 1];
    if (v === undefined) throw Error("#VALUE!");
    return v;
  },
  IFS: (...a) => {
    for (let i = 0; i < a.length; i += 2) if (a[i]) return a[i + 1];
    throw Error("#N/A");
  },
});
Object.assign(FUNCTION_SYNTAX, {
  SUMIFS: "SUMIFS(sum_range, range1, criteria1, …)",
  COUNTIFS: "COUNTIFS(range1, criteria1, …)",
  AVERAGEIFS: "AVERAGEIFS(avg_range, range1, criteria1, …)",
  MEDIAN: "MEDIAN(number1, …)",
  LARGE: "LARGE(range, k)",
  SMALL: "SMALL(range, k)",
  MOD: "MOD(number, divisor)",
  INT: "INT(number)",
  SQRT: "SQRT(number)",
  POWER: "POWER(number, power)",
  ROUNDUP: "ROUNDUP(number, digits)",
  ROUNDDOWN: "ROUNDDOWN(number, digits)",
  SUMPRODUCT: "SUMPRODUCT(array1, array2, …)",
  COUNTBLANK: "COUNTBLANK(range)",
  ISBLANK: "ISBLANK(value)",
  ISNUMBER: "ISNUMBER(value)",
  ISTEXT: "ISTEXT(value)",
  PROPER: "PROPER(text)",
  SUBSTITUTE: "SUBSTITUTE(text, old, new)",
  FIND: "FIND(find, within, [start])",
  SEARCH: "SEARCH(find, within, [start])",
  TEXTJOIN: "TEXTJOIN(delimiter, ignore_empty, text1, …)",
  CONCATENATE: "CONCATENATE(text1, …)",
  REPT: "REPT(text, times)",
  VALUE: "VALUE(text)",
  EXACT: "EXACT(text1, text2)",
  TODAY: "TODAY()",
  NOW: "NOW()",
  DATE: "DATE(year, month, day)",
  YEAR: "YEAR(date)",
  MONTH: "MONTH(date)",
  DAY: "DAY(date)",
  INDEX: "INDEX(range, row, [col])",
  MATCH: "MATCH(value, range, [0 = exact])",
  CHOOSE: "CHOOSE(index, value1, …)",
  IFS: "IFS(test1, value1, test2, value2, …)",
});
Object.assign(FUNCTION_CATEGORIES, {
  Math: [...FUNCTION_CATEGORIES.Math, "INT", "MOD", "SQRT", "POWER", "ROUNDUP", "ROUNDDOWN", "SUMPRODUCT"],
  Statistical: ["MEDIAN", "LARGE", "SMALL", "COUNTBLANK"],
  "Conditional math": [...FUNCTION_CATEGORIES["Conditional math"], "SUMIFS", "COUNTIFS", "AVERAGEIFS"],
  Logical: [...FUNCTION_CATEGORIES.Logical, "IFS", "ISBLANK", "ISNUMBER", "ISTEXT"],
  Lookup: [...FUNCTION_CATEGORIES.Lookup, "INDEX", "MATCH", "CHOOSE"],
  Text: [
    ...FUNCTION_CATEGORIES.Text,
    "PROPER",
    "SUBSTITUTE",
    "FIND",
    "SEARCH",
    "TEXTJOIN",
    "CONCATENATE",
    "REPT",
    "VALUE",
    "EXACT",
  ],
  Date: ["TODAY", "NOW", "DATE", "YEAR", "MONTH", "DAY"],
});
for (const k of Object.values(FUNCTION_CATEGORIES).flat())
  actions["fn-" + k] = () => {
    const c = rawValue(selection.ar, selection.ac);
    startEdit((c[0] === "=" ? c : "=") + k + "(", true);
  };
const _sc = setCellValue;
setCellValue = function (r, c, v) {
  const ok = _sc(r, c, v);
  if (ok && /^=\s*(TODAY|NOW|DATE)\(/i.test(v)) {
    const f = formatFor(cellAddress(r, c));
    if (!f.n) f.n = "date";
  }
  return ok;
};
/* rebuild menus with the new items */
MENU_BAR.Insert[4] = [
  "Function",
  Object.entries(FUNCTION_CATEGORIES).map(([c, l]) => [c, l.map((x) => [x, "fn-" + x])]),
];
MENU_BAR.Edit = [
  ["Undo", "undo", "Ctrl+Z"],
  ["Redo", "redo", "Ctrl+Y"],
  MENU_SEPARATOR,
  ["Cut", "cut", "Ctrl+X"],
  ["Copy", "copy", "Ctrl+C"],
  ["Paste", "paste", "Ctrl+V"],
  [
    "Paste special",
    [
      ["Values only", "ps-v"],
      ["Formulas", "ps-f"],
      ["Formatting only", "ps-fmt"],
      ["Transposed", "ps-t"],
    ],
  ],
  MENU_SEPARATOR,
  ["Delete values", "clear", "Del"],
  [
    "Clear",
    [
      ["Clear all", "clr-all"],
      ["Clear formats", "clr-fmt"],
      ["Clear contents", "clear"],
    ],
  ],
  MENU_SEPARATOR,
  ["Delete row(s)", "delr", "Ctrl+-"],
  ["Delete column(s)", "delc", "Ctrl+-"],
  ["Delete sheet", "delsheet"],
  MENU_SEPARATOR,
  ["Fill down", "fdown", "Ctrl+D"],
  ["Fill right", "fright", "Ctrl+R"],
  MENU_SEPARATOR,
  ["Find", "find", "Ctrl+F"],
  ["Find and replace", "repl", "Ctrl+H"],
  ["Go to…", "goto", "Ctrl+G"],
];
MENU_BAR.Insert.splice(
  0,
  2,
  [
    "Rows",
    [
      ["Row(s) above", "insra"],
      ["Row(s) below", "insrb"],
      ["Delete row(s)", "delr"],
    ],
  ],
  [
    "Columns",
    [
      ["Column(s) left", "inscl"],
      ["Column(s) right", "inscr"],
      ["Delete column(s)", "delc"],
    ],
  ],
);
{
  const i = MENU_BAR.Format.findIndex((x) => x[0] === "Merge cells");
  MENU_BAR.Format.splice(
    i,
    1,
    ["Merge cells", MMG],
    ["Borders", MBD],
    ["Format as table", MTB],
    [
      "Rows & columns",
      [
        ["Hide row(s)", "hider"],
        ["Hide column(s)", "hidec"],
        ["Unhide all rows", "unhr"],
        ["Unhide all columns", "unhc"],
        ["Column width…", "cw"],
        ["AutoFit column width", "af"],
      ],
    ],
  );
}
{
  const i = MENU_BAR.Data.findIndex((x) => x[0] === "Split text to columns");
  MENU_BAR.Data.splice(i, 1, ["Text to Columns… (wizard)", "ttc"]);
}
Object.assign(SHORTCUTS, {});
SHORTCUTS.push(
  ["Ctrl + D / Ctrl + R", "Fill down / Fill right"],
  ["Ctrl + G", "Go to a cell or range"],
  ["Ctrl + ;", "Insert today's date"],
  ["Ctrl + Shift + ;", "Insert current time"],
  ["Alt + =", "AutoSum"],
);
document.addEventListener("keydown", (e) => {
  if (
    e.defaultPrevented ||
    isEditing ||
    qs("#dl") ||
    /INPUT|SELECT|TEXTAREA/.test(document.activeElement.tagName)
  )
    return;
  const m = e.ctrlKey || e.metaKey,
    k = e.key.toLowerCase();
  if (m && k === "d") {
    e.preventDefault();
    fillSelection("d");
  } else if (m && k === "r") {
    e.preventDefault();
    fillSelection("r");
  } else if (m && k === "g") {
    e.preventDefault();
    actions.goto();
  } else if (e.altKey && e.key === "=") {
    e.preventDefault();
    insertAutoSum();
  } else if (m && e.key === ";") {
    e.preventDefault();
    if (setCellValue(selection.ar, selection.ac, String(toExcelSerial(new Date())))) {
      formatFor(cellAddress(selection.ar, selection.ac)).n = "date";
      renderGrid();
      saveWorkbook();
    }
  } else if (m && e.key === ":") {
    e.preventDefault();
    const n = new Date();
    if (setCellValue(selection.ar, selection.ac, n.toTimeString().slice(0, 5))) {
      renderGrid();
      saveWorkbook();
    }
  }
});
