/**
 * simulator-objects.js
 * Font size, row height, case changes, Flash Fill, named ranges, charts, pivot tables,
 * images, shapes and freehand drawing.
 *
 * Learn Excel with Anshu: Practical Simulator. Load order is set in simulator.html;
 * these are plain scripts that share one global scope.
 */

let selectedObjectId = null,
  penOn = false,
  objectDrag = null,
  rowResize = null;
const CHART_COLORS = ["#1a73e8", "#ea4335", "#fbbc04", "#34a853", "#9334e6", "#e8710a", "#00acc1", "#5f6368"],
  sheetObjects = () => activeSheet().ob || (activeSheet().ob = []),
  uid = () => "o" + Date.now().toString(36) + Math.random().toString(36).slice(2, 5),
  rowHeight = (r) => ((activeSheet().rh || {})[r] || 0) * zoomLevel;
const objectLayer = document.createElement("div");
objectLayer.id = "ov";
gridScroller.appendChild(objectLayer);
function changeCaseOfSelection(fn) {
  const b = selectionRect();
  pushUndo();
  let n = 0;
  for (let r = b.r1; r <= b.r2; r++)
    for (let c = b.c1; c <= b.c2; c++) {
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
  showToast(n + " cell(s) changed");
}
const defaultFontSize = () => (matchMedia("(pointer:coarse)").matches ? 15 : 13);
/* A▲ / A▼ move to the next bigger / smaller size in FONT_SIZES. */
function stepFontSize(dir) {
  applyFormat((o) => {
    const now = o.fs || defaultFontSize(),
      next = dir > 0 ? FONT_SIZES.find((x) => x > now) : [...FONT_SIZES].reverse().find((x) => x < now);
    o.fs = next || now;
  });
}
/* Show the size of the active cell in the size box. */
function syncFontSizeBox() {
  const box = qs("#fsz");
  if (!box || document.activeElement === box) return;
  const f = activeSheet().f[cellAddress(selection.ar, selection.ac)];
  box.value = (f && f.fs) || defaultFontSize();
}
qs("#fsz").onchange = (e) => {
  const v = Math.round(+e.target.value);
  if (v >= 1 && v <= 400)
    applyFormat((o) => {
      o.fs = v;
    });
  else showToast("Font size must be between 1 and 400");
  syncFontSizeBox();
  gridScroller.focus();
};
qs("#fsz").onfocus = (e) => e.target.select();
Object.assign(actions, {
  fsup: () => stepFontSize(1),
  fsdn: () => stepFontSize(-1),
  "fs-custom": () =>
    openDialog(
      "Custom font size",
      `<input id="fscv" type="number" min="1" max="400" inputmode="numeric" value="${(activeSheet().f[cellAddress(selection.ar, selection.ac)] || {}).fs || defaultFontSize()}"><p style="color:var(--mut)">Any size from 1 to 400.</p>`,
      () => {
        const v = Math.round(+qs("#fscv").value);
        if (!(v >= 1 && v <= 400)) return dialogError("Use a size from 1 to 400.");
        applyFormat((o) => {
          o.fs = v;
        });
      },
      "Apply",
    ),
  up: () => changeCaseOfSelection((v) => v.toUpperCase()),
  lo: () => changeCaseOfSelection((v) => v.toLowerCase()),
  pr: () => changeCaseOfSelection(properCase),
  wrap: () => toggleFormat("w"),
  rhd: () =>
    openDialog(
      "Row height (pixels)",
      `<input id="rhv" value="${(activeSheet().rh || {})[selection.r1] || 22}">`,
      () => {
        const v = +qs("#rhv").value;
        if (!(v >= 14 && v <= 300)) return dialogError("Use a height from 14 to 300.");
        pushUndo();
        const h = (activeSheet().rh = activeSheet().rh || {});
        for (let r = selection.r1; r <= selection.r2; r++) h[r] = v;
        renderGrid();
        saveWorkbook();
      },
      "Set",
    ),
  arh: () => {
    pushUndo();
    const h = (activeSheet().rh = activeSheet().rh || {});
    for (let r = selection.r1; r <= selection.r2; r++) delete h[r];
    renderGrid();
    saveWorkbook();
  },
  flash: () => flashFill(),
  names: () => openNamesDialog(),
  pivot: () => openPivotDialog(),
  pvr: () => (activeSheet().pv ? buildPivot(activeSheet().pv) : showToast("Open a pivot sheet first")),
  img: () => imgIn.click(),
  pen: () => (penOn ? stopPen() : startPen()),
  "m-chart": () => menuAtButton(MCH),
  "m-draw": () => menuAtButton(MDR),
});
window.addEventListener("pointermove", (e) => {
  if (!rowResize) return;
  const h = Math.max(14, Math.round((rowResize.h + e.clientY - rowResize.y) / zoomLevel));
  (activeSheet().rh = activeSheet().rh || {})[rowResize.r] = h;
  const px = h * zoomLevel + "px";
  [...gridTable.rows[rowResize.r].cells].forEach((c) => (c.style.height = px));
});
window.addEventListener("pointerup", () => {
  if (rowResize) {
    rowResize = null;
    saveWorkbook();
    placeFillHandle();
  }
});
/* Flash Fill */
const W = (s) => s.trim().split(/\s+/).filter(Boolean),
  FLASH_TRANSFORMS = [
    (s) => s.toUpperCase(),
    (s) => s.toLowerCase(),
    properCase,
    (s) => W(s)[0] || "",
    (s) => W(s).slice(-1)[0] || "",
    (s) => W(s)[1] || "",
    (s) =>
      W(s)
        .map((x) => x[0])
        .join("")
        .toUpperCase(),
    (s) =>
      W(s)
        .map((x) => x[0].toUpperCase() + ".")
        .join(""),
    (s) => (W(s).length > 1 ? W(s).slice(-1)[0] + ", " + W(s).slice(0, -1).join(" ") : s),
    (s) => (W(s).length > 1 ? W(s)[0] + " " + W(s).slice(-1)[0][0] + "." : s),
    (s) => W(s).slice(0, -1).join(" "),
    (s) => W(s).reverse().join(" "),
    (s) => W(s).join(".").toLowerCase(),
    (s) => s.split("@")[0],
    (s) => s.split("@")[1] || "",
    (s) => (s.split("@")[1] || "").split(".")[0],
    (s) => s.replace(/\D/g, ""),
    (s) => s.replace(/[^A-Za-z]/g, ""),
    (s) => s.replace(/\s+/g, ""),
    (s) => (/\(([^)]*)\)/.exec(s) || [])[1] || "",
    (s) => s.split(/[-\/ ,.:_]/)[0],
    (s) => s.split(/[-\/ ,.:_]/).slice(-1)[0],
    (s) => s.trim(),
  ];
for (let n = 1; n <= 8; n++)
  FLASH_TRANSFORMS.push(
    (s) => s.slice(0, n),
    (s) => s.slice(-n),
  );
const FLASH_PAIR_TRANSFORMS = [
  (a, b) => a + " " + b,
  (a, b) => b + " " + a,
  (a, b) => a + b,
  (a, b) => b + ", " + a,
  (a, b) => a + "-" + b,
  (a, b) => a + "." + b,
  (a, b) => a + "_" + b,
  (a, b) => (a[0] || "") + (b[0] || ""),
  (a, b) => (a[0] || "").toUpperCase() + ". " + b,
  (a, b) => a + " " + (b[0] || "") + ".",
].flatMap((f) => [f, (a, b) => f(a, b).toLowerCase(), (a, b) => f(a, b).toUpperCase()]);
const flashFillCandidates = (n) => {
  const o = [];
  for (let k = 0; k < n; k++) FLASH_TRANSFORMS.forEach((T) => o.push((x) => T(x[k] || "")));
  for (let k = 0; k + 1 < n; k++)
    FLASH_PAIR_TRANSFORMS.forEach((T) => o.push((x) => T(x[k + 1] || "", x[k] || "")));
  return o;
};
function fitFlashFillPattern(ex, C) {
  let best = null,
    bl = 0;
  for (const pass of [0, 1])
    for (const T of C) {
      const e0 = ex[0],
        t0 = T(e0.src);
      if (t0.length < (pass ? 2 : 1)) continue;
      const i = e0.out.indexOf(t0);
      if (i < 0) continue;
      const pre = e0.out.slice(0, i),
        suf = e0.out.slice(i + t0.length);
      if (!pass && (pre || suf)) continue;
      if (ex.every((e) => e.out === pre + T(e.src) + suf)) {
        if (!pass) return (v) => T(v);
        if (t0.length > bl) {
          bl = t0.length;
          best = (v) => pre + T(v) + suf;
        }
      }
    }
  return best;
}
function flashFill() {
  const c = selection.ac;
  if (c < 1) return showToast("Flash Fill needs data in the column to the left");
  const last = lastDataRow(),
    st = selection.ar < 2 ? 1 : 2,
    S = (r) =>
      Array.from(
        {
          length: Math.min(c, 8),
        },
        (_, k) => String(displayText(cellAddress(r, c - 1 - k))[0]).trim(),
      ),
    ex = [];
  for (let r = st; r <= last; r++) {
    const o = rawValue(r, c);
    if (o !== "" && o[0] !== "=" && S(r).some(Boolean))
      ex.push({
        src: S(r),
        out: o,
      });
  }
  if (!ex.length) return showToast("Type an example in the first cell(s) of this column, then press Ctrl+E");
  const fn = fitFlashFillPattern(ex, flashFillCandidates(Math.min(c, 8)));
  if (!fn) return showToast("Flash Fill could not see a pattern. Type one or two more examples.");
  pushUndo();
  let n = 0;
  for (let r = st; r <= last; r++)
    if (rawValue(r, c) === "" && S(r).some(Boolean)) {
      const v = fn(S(r));
      if (v !== "") {
        activeSheet().d[cellAddress(r, c)] = v;
        n++;
      }
    }
  renderGrid();
  saveWorkbook();
  showToast("Flash Fill filled " + n + " cell(s)", "Undo", undo);
}
/* Named ranges */
function openNamesDialog() {
  const nm = workbook.names || {},
    b = selectionRect();
  openDialog(
    "Named ranges",
    `<div id="nml">${
      Object.entries(nm)
        .map(
          ([k, q]) =>
            `<div class="row"><span><b>${escapeHtml(k)}</b> = ${escapeHtml(q.sh)}!${q.ref}</span><button data-nmd="${escapeHtml(k)}">✕</button></div>`,
        )
        .join("") || "<p>No named ranges yet. Example: name Salary for E2:E9, then use =SUM(Salary).</p>"
    }</div><input id="nm_n" placeholder="Name (e.g. Salary)"><input id="nm_r" value="${rangeToText(b)}" placeholder="Range e.g. E2:E9">`,
    () => {
      const n = qs("#nm_n").value.trim().toUpperCase(),
        q = parseRange(qs("#nm_r").value);
      if (
        !/^[A-Z_][A-Z0-9_.]*$/.test(n) ||
        /^[A-Z]{1,3}\d+$/.test(n) ||
        FUNCTIONS[n] ||
        ["IF", "IFERROR", "TRUE", "FALSE"].includes(n)
      )
        return dialogError("Use letters, digits, _ . (not like A1, not a function name).");
      if (!q) return dialogError("Enter a range like E2:E9.");
      pushUndo();
      (workbook.names = workbook.names || {})[n] = {
        sh: activeSheet().name,
        ref: rangeToText(q),
      };
      calcCache = {};
      renderGrid();
      saveWorkbook();
      showToast("Name added: " + n);
    },
    "Add name",
  );
}
document.addEventListener("click", (e) => {
  const b = e.target.closest("[data-nmd]");
  if (b) {
    pushUndo();
    delete workbook.names[b.dataset.nmd];
    calcCache = {};
    renderGrid();
    saveWorkbook();
    openNamesDialog();
  }
});
/* floating objects: charts, images, shapes, drawings */
const niceStep = (r, n) => {
  const p = Math.pow(10, Math.floor(Math.log10(r / n))),
    f = r / n / p;
  return (f < 1.5 ? 1 : f < 3 ? 2 : f < 7 ? 5 : 10) * p;
};
function chartDataFrom(o) {
  const g = parseRange(o.rng);
  if (!g) return null;
  const M = [];
  for (let r = g.r1; r <= g.r2; r++) {
    const w = [];
    for (let c = g.c1; c <= g.c2; c++) w.push(safeCellValue(r, c));
    M.push(w);
  }
  const isT = (v) => v !== "" && typeof v !== "number",
    hasH = M.length > 1 && M[0].some(isT) && M[1].some((v) => typeof v === "number"),
    B = hasH ? M.slice(1) : M,
    hasC = B.length > 0 && B.every((r) => isT(r[0]) || r[0] === "");
  const sc = [];
  for (let c = hasC ? 1 : 0; c < M[0].length; c++)
    sc.push({
      name: hasH ? String(M[0][c]) : "Series " + (sc.length + 1),
      vals: B.map((r) => (typeof r[c] === "number" ? r[c] : 0)),
    });
  return {
    cats: B.map((r, i) => (hasC ? String(r[0]) : String(i + 1))),
    sc,
  };
}
function chartSvg(o) {
  const d = chartDataFrom(o),
    W = o.w,
    H = o.h;
  if (!d || !d.sc.length)
    return `<svg viewBox="0 0 ${W} ${H}"><text x="10" y="24" fill="currentColor">No numbers in the chart range</text></svg>`;
  let s = `<svg viewBox="0 0 ${W} ${H}" preserveAspectRatio="none" font-family="system-ui,sans-serif" font-size="11" fill="currentColor"><text x="${W / 2}" y="18" text-anchor="middle" font-size="14" font-weight="600">${escapeHtml(o.title || "")}</text>`;
  if (o.type === "pie") {
    const v = d.sc[0].vals.map((x) => Math.max(0, x)),
      T = sumOf(v) || 1,
      cx = W * 0.36,
      cy = H / 2 + 8,
      R = Math.max(20, Math.min(W * 0.28, H / 2 - 30));
    let a = -Math.PI / 2;
    v.forEach((x, i) => {
      const b = a + (x / T) * 2 * Math.PI,
        p = (t) => [cx + R * Math.cos(t), cy + R * Math.sin(t)],
        [x1, y1] = p(a),
        [x2, y2] = p(b);
      s +=
        x / T > 0.9999
          ? `<circle cx="${cx}" cy="${cy}" r="${R}" fill="${CHART_COLORS[i % 8]}"/>`
          : `<path d="M${cx},${cy}L${x1},${y1}A${R},${R} 0 ${b - a > Math.PI ? 1 : 0} 1 ${x2},${y2}Z" fill="${CHART_COLORS[i % 8]}" stroke="var(--card)"/>`;
      a = b;
    });
    d.cats
      .slice(0, 12)
      .forEach(
        (c, i) =>
          (s += `<rect x="${W * 0.68}" y="${34 + i * 16}" width="10" height="10" fill="${CHART_COLORS[i % 8]}"/><text x="${W * 0.68 + 14}" y="${43 + i * 16}">${escapeHtml(c.slice(0, 12))} ${Math.round((v[i] / T) * 100)}%</text>`),
      );
    return s + "</svg>";
  }
  const lg = d.sc.length > 1,
    L0 = 46,
    Tp = 30,
    Rt = lg ? 100 : 14,
    Bt = 34,
    pw = W - L0 - Rt,
    ph = H - Tp - Bt,
    all = d.sc.flatMap((x) => x.vals),
    mx0 = Math.max(0, ...all),
    mn = Math.min(0, ...all),
    step = niceStep(mx0 - mn || 1, 5),
    mx = Math.ceil(mx0 / step - 1e-9) * step,
    mi = Math.floor(mn / step + 1e-9) * step,
    rg = mx - mi || 1,
    hor = o.type === "bar",
    n = d.cats.length,
    ns = d.sc.length,
    Y = (v) => Tp + ph - ((v - mi) / rg) * ph,
    bw = (hor ? ph : pw) / n;
  for (let t = mi; t <= mx + 1e-9; t += step) {
    const q = hor ? L0 + ((t - mi) / rg) * pw : Y(t);
    s += hor
      ? `<line x1="${q}" x2="${q}" y1="${Tp}" y2="${Tp + ph}" stroke="currentColor" opacity=".15"/><text x="${q}" y="${Tp + ph + 14}" text-anchor="middle">${+t.toFixed(4)}</text>`
      : `<line x1="${L0}" x2="${L0 + pw}" y1="${q}" y2="${q}" stroke="currentColor" opacity=".15"/><text x="${L0 - 4}" y="${q + 4}" text-anchor="end">${+t.toFixed(4)}</text>`;
  }
  d.cats.forEach((c, i) => {
    const q = (hor ? Tp : L0) + bw * i + bw / 2;
    s += hor
      ? `<text x="${L0 - 4}" y="${q + 4}" text-anchor="end">${escapeHtml(c.slice(0, 8))}</text>`
      : `<text x="${q}" y="${Tp + ph + 14}" text-anchor="middle">${escapeHtml(c.slice(0, 9))}</text>`;
  });
  d.sc.forEach((sr, k) => {
    const col = CHART_COLORS[k % 8];
    if (o.type === "line") {
      const pts = sr.vals.map((v, i) => [L0 + bw * i + bw / 2, Y(v)]);
      s +=
        `<polyline fill="none" stroke="${col}" stroke-width="2" points="${pts.map((q) => q.join(",")).join(" ")}"/>` +
        pts.map((q) => `<circle cx="${q[0]}" cy="${q[1]}" r="3" fill="${col}"/>`).join("");
    } else
      sr.vals.forEach((v, i) => {
        const w = (bw * 0.8) / ns,
          off = bw * 0.1 + w * k;
        if (hor) {
          const x0 = L0 + ((Math.min(0, v) - mi) / rg) * pw,
            x1 = L0 + ((Math.max(0, v) - mi) / rg) * pw;
          s += `<rect x="${x0}" y="${Tp + bw * i + off}" width="${Math.max(1, x1 - x0)}" height="${w}" fill="${col}"/>`;
        } else {
          const y0 = Y(Math.max(0, v)),
            y1 = Y(Math.min(0, v));
          s += `<rect x="${L0 + bw * i + off}" y="${y0}" width="${w}" height="${Math.max(1, y1 - y0)}" fill="${col}"/>`;
        }
      });
  });
  if (lg)
    d.sc.forEach(
      (sr, k) =>
        (s += `<rect x="${W - Rt + 8}" y="${34 + k * 16}" width="10" height="10" fill="${CHART_COLORS[k % 8]}"/><text x="${W - Rt + 22}" y="${43 + k * 16}">${escapeHtml(sr.name.slice(0, 10))}</text>`),
    );
  return s + "</svg>";
}
function shapeSvg(o) {
  const w = o.w,
    h = o.h,
    f = o.nofill ? "none" : o.fill,
    st = o.nostroke ? "none" : o.stroke,
    sw = o.sw || 2;
  let b = "";
  if (o.sh === "rect")
    b = `<rect x="2" y="2" width="${w - 4}" height="${h - 4}" fill="${f}" stroke="${st}" stroke-width="${sw}"/>`;
  else if (o.sh === "rrect")
    b = `<rect x="2" y="2" rx="14" width="${w - 4}" height="${h - 4}" fill="${f}" stroke="${st}" stroke-width="${sw}"/>`;
  else if (o.sh === "ellipse")
    b = `<ellipse cx="${w / 2}" cy="${h / 2}" rx="${w / 2 - 2}" ry="${h / 2 - 2}" fill="${f}" stroke="${st}" stroke-width="${sw}"/>`;
  else if (o.sh === "line" || o.sh === "arrow")
    b =
      `<line x1="2" y1="${h / 2}" x2="${w - 2}" y2="${h / 2}" stroke="${o.stroke}" stroke-width="${sw}"/>` +
      (o.sh === "arrow"
        ? `<polygon points="${w - 2},${h / 2} ${w - 14},${h / 2 - 7} ${w - 14},${h / 2 + 7}" fill="${o.stroke}"/>`
        : "");
  if (o.text)
    b += `<text x="${w / 2}" y="${h / 2}" text-anchor="middle" dominant-baseline="middle" font-size="${o.fs || 16}" fill="${o.tc || "currentColor"}">${escapeHtml(o.text)}</text>`;
  return `<svg viewBox="0 0 ${w} ${h}" preserveAspectRatio="none">${b}</svg>`;
}
const objectHtml = (o) =>
  o.k === "chart"
    ? chartSvg(o)
    : o.k === "img"
      ? `<img src="${o.src}" alt="" draggable="false">`
      : o.k === "path"
        ? `<svg viewBox="0 0 ${o.w} ${o.h}" preserveAspectRatio="none"><polyline fill="none" stroke="${o.col}" stroke-width="${o.sw}" stroke-linecap="round" stroke-linejoin="round" points="${o.pts.map((q) => (q[0] * o.w).toFixed(1) + "," + (q[1] * o.h).toFixed(1)).join(" ")}"/></svg>`
        : shapeSvg(o);
function renderObjects() {
  objectLayer.innerHTML = "";
  sheetObjects().forEach((o) => {
    const d = document.createElement("div");
    d.className = "ob" + (o.id === selectedObjectId ? " on" : "") + (o.k === "chart" ? "" : " nb");
    d.dataset.id = o.id;
    d.style.cssText = `left:${o.x}px;top:${o.y}px;width:${o.w}px;height:${o.h}px`;
    d.innerHTML =
      objectHtml(o) +
      `<i class="rzo"></i><b class="xo" title="Delete">✕</b>${o.k === "chart" || o.k === "shape" ? '<b class="eo" title="Edit">✎</b>' : ""}`;
    objectLayer.appendChild(d);
  });
}
function addObject(o) {
  const td = cellElements[selection.ar][selection.ac];
  o.x = td.offsetLeft + 10;
  o.y = td.offsetTop + td.offsetHeight + 6;
  o.id = uid();
  pushUndo();
  sheetObjects().push(o);
  selectedObjectId = o.id;
  renderObjects();
  saveWorkbook();
}
function deleteObject(id) {
  pushUndo();
  activeSheet().ob = sheetObjects().filter((x) => x.id !== id);
  selectedObjectId = null;
  renderObjects();
  saveWorkbook();
}
objectLayer.addEventListener("pointerdown", (e) => {
  const d = e.target.closest(".ob");
  if (!d) return;
  e.stopPropagation();
  const o = sheetObjects().find((x) => x.id === d.dataset.id);
  if (!o) return;
  if (e.target.classList.contains("xo")) {
    deleteObject(o.id);
    return;
  }
  if (e.target.classList.contains("eo")) {
    selectedObjectId = o.id;
    o.k === "chart" ? openChartDialog(o) : openShapeDialog(o);
    return;
  }
  if (isEditing) commitEdit(0, 0);
  selectedObjectId = o.id;
  qsa(".ob").forEach((x) => x.classList.toggle("on", x === d));
  d.setPointerCapture(e.pointerId);
  objectDrag = {
    o,
    d,
    rz: e.target.classList.contains("rzo"),
    x: e.clientX,
    y: e.clientY,
    ox: o.x,
    oy: o.y,
    ow: o.w,
    oh: o.h,
    moved: false,
    snap: takeSnapshot(),
  };
  e.preventDefault();
});
objectLayer.addEventListener("pointermove", (e) => {
  if (!objectDrag) return;
  const dx = e.clientX - objectDrag.x,
    dy = e.clientY - objectDrag.y;
  if (Math.abs(dx) + Math.abs(dy) > 2) objectDrag.moved = true;
  if (objectDrag.rz) {
    objectDrag.o.w = Math.max(40, objectDrag.ow + dx);
    objectDrag.o.h = Math.max(24, objectDrag.oh + dy);
    objectDrag.d.style.width = objectDrag.o.w + "px";
    objectDrag.d.style.height = objectDrag.o.h + "px";
  } else {
    objectDrag.o.x = Math.max(0, objectDrag.ox + dx);
    objectDrag.o.y = Math.max(0, objectDrag.oy + dy);
    objectDrag.d.style.left = objectDrag.o.x + "px";
    objectDrag.d.style.top = objectDrag.o.y + "px";
  }
});
objectLayer.addEventListener("pointerup", () => {
  if (!objectDrag) return;
  const m = objectDrag.moved,
    sn = objectDrag.snap;
  objectDrag = null;
  if (m) {
    undoStack.push(sn);
    if (undoStack.length > 60) undoStack.shift();
    redoStack = [];
    renderObjects();
    saveWorkbook();
  }
});
objectLayer.addEventListener("dblclick", (e) => {
  const d = e.target.closest(".ob");
  if (!d) return;
  const o = sheetObjects().find((x) => x.id === d.dataset.id);
  if (o && o.k === "chart") openChartDialog(o);
  else if (o && o.k === "shape") openShapeDialog(o);
});
document.addEventListener(
  "pointerdown",
  (e) => {
    if (selectedObjectId && !e.target.closest(".ob,#dl,#cm,#toast")) {
      selectedObjectId = null;
      qsa(".ob.on").forEach((x) => x.classList.remove("on"));
    }
  },
  true,
);
document.addEventListener(
  "keydown",
  (e) => {
    if (
      selectedObjectId &&
      e.key === "Delete" &&
      !isEditing &&
      !qs("#dl") &&
      !/INPUT|SELECT|TEXTAREA/.test(document.activeElement.tagName)
    ) {
      e.preventDefault();
      e.stopImmediatePropagation();
      deleteObject(selectedObjectId);
    } else if (e.key === "Escape" && penOn) stopPen();
    else if (
      (e.ctrlKey || e.metaKey) &&
      e.key.toLowerCase() === "e" &&
      !isEditing &&
      !qs("#dl") &&
      !/INPUT|SELECT|TEXTAREA/.test(document.activeElement.tagName)
    ) {
      e.preventDefault();
      flashFill();
    }
  },
  true,
);
function openChartDialog(o, type) {
  const isNew = !o,
    b = selectionRect(),
    one = b.c1 === b.c2 && b.r1 === b.r2;
  if (isNew)
    o = {
      k: "chart",
      type: type || "col",
      rng: rangeToText(
        one
          ? {
              c1: 0,
              c2: dataRegion().c2,
              r1: 1,
              r2: lastDataRow(),
            }
          : b,
      ),
      title: "",
      w: 440,
      h: 280,
    };
  openDialog(
    isNew ? "Insert chart" : "Edit chart",
    `<label>Type <select id="ch_t">${[
      ["col", "Column"],
      ["bar", "Bar"],
      ["line", "Line"],
      ["pie", "Pie"],
    ]
      .map(([k, l]) => `<option value="${k}" ${o.type === k ? "selected" : ""}>${l}</option>`)
      .join(
        "",
      )}</select></label><input id="ch_r" value="${o.rng}" placeholder="Data range e.g. A1:B9"><input id="ch_n" value="${escapeHtml(o.title)}" placeholder="Chart title"><p style="color:var(--mut)">First row = series names, first column = labels (if text).</p>`,
    () => {
      if (!parseRange(qs("#ch_r").value)) return dialogError("Enter a range like A1:B9.");
      if (!isNew) pushUndo();
      o.type = qs("#ch_t").value;
      o.rng = qs("#ch_r").value.toUpperCase();
      o.title = qs("#ch_n").value;
      if (isNew) addObject(o);
      else {
        renderObjects();
        saveWorkbook();
      }
    },
    isNew ? "Insert" : "Save",
  );
}
function openShapeDialog(o) {
  openDialog(
    "Edit shape",
    `<input id="sh_t" value="${escapeHtml(o.text || "")}" placeholder="Text inside shape"><label>Fill <input type="color" id="sh_f" value="${o.fill || "#c6efce"}"></label> <label><input type="checkbox" id="sh_nf" ${o.nofill ? "checked" : ""} style="width:auto"> No fill</label><br><label>Border <input type="color" id="sh_s" value="${o.stroke || "#1d6f42"}"></label> <label>Width <input id="sh_w" type="number" value="${o.sw || 2}" min="0" max="12" style="width:70px"></label> <label>Text size <input id="sh_z" type="number" value="${o.fs || 16}" min="8" max="72" style="width:70px"></label>`,
    () => {
      pushUndo();
      o.text = qs("#sh_t").value;
      o.fill = qs("#sh_f").value;
      o.nofill = qs("#sh_nf").checked;
      o.stroke = qs("#sh_s").value;
      o.sw = +qs("#sh_w").value;
      o.nostroke = !o.sw;
      o.fs = +qs("#sh_z").value || 16;
      renderObjects();
      saveWorkbook();
    },
    "Save",
  );
}
for (const t of ["col", "bar", "line", "pie"]) actions["ch-" + t] = () => openChartDialog(null, t);
for (const k of ["rect", "rrect", "ellipse", "line", "arrow", "text"])
  actions["sh-" + k] = () =>
    addObject(
      k === "text"
        ? {
            k: "shape",
            sh: "text",
            w: 160,
            h: 44,
            fill: "none",
            nofill: 1,
            stroke: "none",
            nostroke: 1,
            sw: 0,
            text: "Text",
            fs: 16,
          }
        : k === "line" || k === "arrow"
          ? {
              k: "shape",
              sh: k,
              w: 170,
              h: 24,
              stroke: "#202124",
              sw: 3,
            }
          : {
              k: "shape",
              sh: k,
              w: 150,
              h: 90,
              fill: "#c6efce",
              stroke: "#1d6f42",
              sw: 2,
              text: "",
            },
    );
const imgIn = document.createElement("input");
imgIn.type = "file";
imgIn.accept = "image/*";
imgIn.hidden = true;
document.body.appendChild(imgIn);
imgIn.onchange = () => {
  const f = imgIn.files[0];
  if (!f) return;
  const fr = new FileReader();
  fr.onload = () => {
    const im = new Image();
    im.onload = () => {
      const k = Math.min(1, 900 / Math.max(im.width, im.height)),
        c = document.createElement("canvas");
      c.width = Math.round(im.width * k);
      c.height = Math.round(im.height * k);
      c.getContext("2d").drawImage(im, 0, 0, c.width, c.height);
      const src = c.toDataURL(f.type === "image/png" ? "image/png" : "image/jpeg", 0.82),
        w = Math.min(320, c.width);
      addObject({
        k: "img",
        src,
        w,
        h: Math.round((w * c.height) / c.width),
      });
    };
    im.onerror = () => showToast("Could not read that image");
    im.src = fr.result;
  };
  fr.readAsDataURL(f);
  imgIn.value = "";
};
function stopPen() {
  penOn = false;
  const p = qs("#pen");
  if (p) p.remove();
  showToast("Pen off");
}
function startPen() {
  penOn = true;
  const r = gridScroller.getBoundingClientRect(),
    p = document.createElement("div");
  p.id = "pen";
  p.style.cssText = `left:${r.left}px;top:${r.top}px;width:${gridScroller.clientWidth}px;height:${gridScroller.clientHeight}px`;
  p.innerHTML =
    '<svg style="width:100%;height:100%"><polyline fill="none" stroke="#1a73e8" stroke-width="3" stroke-linecap="round" stroke-linejoin="round"/></svg>';
  document.body.appendChild(p);
  const pl = p.querySelector("polyline");
  let pts = null;
  showToast("Pen on: draw with finger or mouse. Press Esc or choose Drawing → Pen again to stop.");
  p.addEventListener("pointerdown", (e) => {
    p.setPointerCapture(e.pointerId);
    pts = [[e.clientX, e.clientY]];
    pl.setAttribute("points", e.clientX - r.left + "," + (e.clientY - r.top));
  });
  p.addEventListener("pointermove", (e) => {
    if (!pts) return;
    pts.push([e.clientX, e.clientY]);
    pl.setAttribute("points", pts.map((q) => q[0] - r.left + "," + (q[1] - r.top)).join(" "));
  });
  p.addEventListener("pointerup", () => {
    if (!pts) return;
    const xs = pts.map((q) => q[0]),
      ys = pts.map((q) => q[1]),
      x0 = Math.min(...xs),
      y0 = Math.min(...ys),
      w = Math.max(8, Math.max(...xs) - x0),
      h = Math.max(8, Math.max(...ys) - y0);
    if (pts.length > 2) {
      pushUndo();
      const o = {
        id: uid(),
        k: "path",
        x: x0 - r.left + gridScroller.scrollLeft,
        y: y0 - r.top + gridScroller.scrollTop,
        w,
        h,
        col: "#1a73e8",
        sw: 3,
        pts: pts.map((q) => [(q[0] - x0) / w, (q[1] - y0) / h]),
      };
      sheetObjects().push(o);
      renderObjects();
      saveWorkbook();
    }
    pts = null;
    pl.setAttribute("points", "");
  });
}
/* Pivot table */
function openPivotDialog() {
  const g0 = dataRegion(),
    b = selectionRect(),
    one = b.c1 === b.c2 && b.r1 === b.r2,
    G = one
      ? {
          c1: 0,
          c2: g0.c2,
          r1: 1,
          r2: lastDataRow(),
        }
      : b;
  if (G.r2 - G.r1 < 1) return showToast("Select a data range with a header row first");
  const heads = [],
    isNum = [];
  for (let c = G.c1; c <= G.c2; c++) {
    heads.push(String(safeCellValue(G.r1, c) || colLetter(c)));
    isNum.push(typeof safeCellValue(G.r1 + 1, c) === "number");
  }
  let dr = isNum.findIndex((x, i) => !x && i > 0);
  if (dr < 0) dr = 0;
  let dv = isNum.lastIndexOf(true);
  if (dv < 0) dv = heads.length - 1;
  const opt = (sx) =>
    heads
      .map((h, i) => `<option value="${G.c1 + i}" ${i === sx ? "selected" : ""}>${escapeHtml(h)}</option>`)
      .join("");
  openDialog(
    "Create pivot table",
    `<p>Source: ${rangeToText(G)} (first row = headers). The pivot opens in a new sheet.</p><label>Rows <select id="pv_r">${opt(dr)}</select></label> <label>Columns <select id="pv_c"><option value="-1">(none)</option>${opt(-1)}</select></label><br><label>Values <select id="pv_v">${opt(dv)}</select></label> <label>Summarize by <select id="pv_a">${["sum", "count", "average", "min", "max"].map((x) => `<option value="${x}">${x[0].toUpperCase() + x.slice(1)}</option>`).join("")}</select></label>`,
    () => {
      const def = {
        sh: activeSheet().name,
        g: G,
        row: +qs("#pv_r").value,
        col: +qs("#pv_c").value,
        val: +qs("#pv_v").value,
        agg: qs("#pv_a").value,
      };
      pushUndo();
      let n = 1;
      while (findSheet("Pivot" + n)) n++;
      workbook.sheets.push({
        name: "Pivot" + n,
        d: {},
        f: {},
        pv: def,
      });
      switchSheet(workbook.sheets.length - 1);
      showToast("Pivot created. After changing the source, use Data → Refresh pivot.");
    },
    "Create",
  );
}
function buildPivot(def) {
  const src = findSheet(def.sh);
  if (!src) return showToast("Pivot source sheet not found");
  const G = def.g,
    cvs = (r, c) => {
      try {
        return cellValue(src, cellAddress(r, c));
      } catch (e) {
        return "";
      }
    },
    rows = new Map(),
    cols = new Set();
  for (let r = G.r1 + 1; r <= G.r2; r++) {
    const rk = String(cvs(r, def.row));
    if (rk === "") continue;
    const ck = def.col >= 0 ? String(cvs(r, def.col)) : "Total";
    cols.add(ck);
    if (!rows.has(rk)) rows.set(rk, {});
    const o = rows.get(rk);
    (o[ck] = o[ck] || []).push(cvs(r, def.val));
  }
  const agg = (a) => {
      const n = a.filter((x) => typeof x === "number");
      switch (def.agg) {
        case "count":
          return a.filter((x) => x !== "").length;
        case "sum":
          return sumOf(n);
        case "average":
          return n.length ? sumOf(n) / n.length : 0;
        case "min":
          return n.length ? Math.min(...n) : 0;
        default:
          return n.length ? Math.max(...n) : 0;
      }
    },
    srt = (a, b) =>
      a.localeCompare(b, undefined, {
        numeric: true,
        sensitivity: "base",
      }),
    RK = [...rows.keys()].sort(srt),
    CK = [...cols].sort(srt),
    hd = (c) => String(cvs(G.r1, c)),
    out = {},
    f = {},
    lab = {
      sum: "Sum",
      count: "Count",
      average: "Average",
      min: "Min",
      max: "Max",
    }[def.agg];
  const put = (r, c, v, b) => {
    if (r > NUM_ROWS || c >= NUM_COLS) return;
    const k = cellAddress(r, c);
    out[k] = String(v);
    if (b)
      f[k] = {
        b: 1,
        bg: "#e3f3ea",
      };
  };
  put(1, 0, lab + " of " + hd(def.val), 1);
  if (def.col >= 0) put(1, 1, hd(def.col), 1);
  put(2, 0, hd(def.row), 1);
  CK.forEach((c, j) => put(2, 1 + j, c, 1));
  if (def.col >= 0) put(2, 1 + CK.length, "Grand Total", 1);
  RK.forEach((rk, i) => {
    let all = [];
    CK.forEach((c, j) => {
      const a = rows.get(rk)[c] || [];
      all = all.concat(a);
      if (a.length) put(3 + i, 1 + j, +agg(a).toFixed(4), 0);
    });
    put(3 + i, 0, rk, 0);
    if (def.col >= 0) put(3 + i, 1 + CK.length, +agg(all).toFixed(4), 1);
  });
  const tr = 3 + RK.length;
  put(tr, 0, "Grand Total", 1);
  let tot = [];
  CK.forEach((c, j) => {
    let a = [];
    RK.forEach((rk) => (a = a.concat(rows.get(rk)[c] || [])));
    tot = tot.concat(a);
    put(tr, 1 + j, +agg(a).toFixed(4), 1);
  });
  if (def.col >= 0) put(tr, 1 + CK.length, +agg(tot).toFixed(4), 1);
  activeSheet().d = out;
  activeSheet().f = f;
  calcCache = {};
  renderGrid();
  saveWorkbook();
}
const _go = switchSheet;
switchSheet = function (i) {
  _go(i);
  if (activeSheet().pv) buildPivot(activeSheet().pv);
};
/* menus */
const MCH = [
    ["Column chart", "ch-col"],
    ["Bar chart", "ch-bar"],
    ["Line chart", "ch-line"],
    ["Pie chart", "ch-pie"],
  ],
  MDR = [
    ["Rectangle", "sh-rect"],
    ["Rounded rectangle", "sh-rrect"],
    ["Ellipse", "sh-ellipse"],
    ["Line", "sh-line"],
    ["Arrow", "sh-arrow"],
    ["Text box", "sh-text"],
    MENU_SEPARATOR,
    ["Freehand pen (on/off)", "pen"],
  ];
{
  const I = MENU_BAR.Insert,
    sw = (l, it) => {
      const i = I.findIndex((x) => x[0] === l);
      I[i] = it;
    };
  sw("Chart", ["Chart", MCH]);
  sw("Pivot table", ["Pivot table", "pivot"]);
  sw("Image", ["Image (from file)", "img"]);
  sw("Drawing", ["Drawing", MDR]);
  const D = MENU_BAR.Data,
    sd = (l, it) => {
      const i = D.findIndex((x) => x[0] === l);
      D[i] = it;
    };
  sd("Flash Fill (Ctrl+E)", ["Flash Fill", "flash", "Ctrl+E"]);
  sd("Named ranges", ["Named ranges…", "names"]);
  D.push(["Refresh pivot", "pvr"]);
  const F0 = MENU_BAR.Format,
    t = F0.find((x) => x[0] === "Text");
  t[1].push(["UPPERCASE", "up"], ["lowercase", "lo"], ["Proper Case", "pr"], ["Wrap text", "wrap"]);
  F0.splice(
    F0.findIndex((x) => x[0] === "Font size"),
    0,
    ["Increase font size", "fsup"],
    ["Decrease font size", "fsdn"],
    ["Row height…", "rhd"],
    ["AutoFit row height", "arh"],
  );
}
SHORTCUTS.push(
  ["Ctrl + E", "Flash Fill"],
  ["Delete (object selected)", "Delete the selected chart / image / shape"],
);
