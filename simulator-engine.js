/**
 * simulator-engine.js
 * Formula engine: parser, evaluator, worksheet functions and Excel-style reference adjustment.
 * No DOM access in this file, so it can be tested on its own.
 *
 * Learn Excel with Anshu: Practical Simulator. Load order is set in simulator.html;
 * these are plain scripts that share one global scope.
 */

const NUM_COLS = 26,
  NUM_ROWS = 100,
  colLetter = (i) => String.fromCharCode(65 + i),
  colIndex = (s) =>
    s
      .toUpperCase()
      .split("")
      .reduce((a, c) => a * 26 + c.charCodeAt(0) - 64, 0) - 1;
const REF_PATTERN =
  /(?<![\w.$])((?:'[^']+'|[A-Za-z_][\w.]*)!)?(\$?)([A-Za-z]{1,2})(\$?)(\d+)(?::(\$?)([A-Za-z]{1,2})(\$?)(\d+))?(?![\w(])/g;
const mapFormulaRefs = (f, fn) =>
  f
    .split('"')
    .map((s, i) => (i % 2 ? s : s.replace(REF_PATTERN, fn)))
    .join('"');
/* Excel-style adjustment. axis r|c, at = 1-based index, n>0 insert n, n<0 delete -n */
function adjustFormula(f, fsheet, esheet, axis, at, n) {
  return mapFormulaRefs(f, (m, sp, d1, c1, d2, r1, d3, c2, d4, r2) => {
    const tgt = sp ? sp.slice(0, -1).replace(/^'|'$/g, "") : fsheet;
    if (tgt !== esheet) return m;
    const rng = c2 !== undefined,
      a = axis === "r" ? +r1 : colIndex(c1) + 1,
      b = rng ? (axis === "r" ? +r2 : colIndex(c2) + 1) : a;
    let na, nb;
    if (n > 0) {
      na = a >= at ? a + n : a;
      nb = b >= at ? b + n : b;
    } else {
      const k = -n,
        e = at + k - 1;
      if (a >= at && b <= e) return (sp || "") + "#REF!";
      na = a < at ? a : a > e ? a - k : at;
      nb = b < at ? b : b > e ? b - k : at - 1;
    }
    const P = sp || "";
    return axis === "r"
      ? P + d1 + c1 + d2 + na + (rng ? ":" + d3 + c2 + d4 + nb : "")
      : P + d1 + colLetter(na - 1) + d2 + r1 + (rng ? ":" + d3 + colLetter(nb - 1) + d4 + r2 : "");
  });
}
/* copy/paste: relative parts move, $ parts stay */
function shiftRelativeRefs(f, dr, dc) {
  return mapFormulaRefs(f, (m, sp, d1, c1, d2, r1, d3, c2, d4, r2) => {
    const col = (d, c) =>
        d ? c : colIndex(c) + dc < 0 || colIndex(c) + dc >= NUM_COLS ? null : colLetter(colIndex(c) + dc),
      row = (d, r) => (d ? +r : +r + dr < 1 || +r + dr > NUM_ROWS ? null : +r + dr);
    const A = col(d1, c1),
      B = row(d2, r1);
    if (A === null || B === null) return "#REF!";
    let o = (sp || "") + d1 + A + d2 + B;
    if (c2 !== undefined) {
      const C = col(d3, c2),
        D = row(d4, r2);
      if (C === null || D === null) return "#REF!";
      o += ":" + d3 + C + d4 + D;
    }
    return o;
  });
}
const TOKEN_PATTERN =
  /\s*(?:(\d+\.?\d*(?:[eE][+-]?\d+)?)|"((?:[^"]|"")*)"|(#REF!)|((?:'[^']+'|[A-Za-z_][\w.]*)!)?(\$?[A-Za-z]{1,2}\$?\d+)(?::(\$?[A-Za-z]{1,2}\$?\d+))?(?![\w(])|([A-Za-z_][\w.]*)|(<>|<=|>=|[-+*\/^&=<>(),]))/y;
function parseFormula(s) {
  const T = [];
  TOKEN_PATTERN.lastIndex = 0;
  let m;
  while (TOKEN_PATTERN.lastIndex < s.length && !/^\s*$/.test(s.slice(TOKEN_PATTERN.lastIndex))) {
    if (!(m = TOKEN_PATTERN.exec(s))) throw Error("#NAME?");
    T.push(m);
  }
  let p = 0;
  const pk = () => T[p],
    isO = (o) => pk() && pk()[8] === o,
    PR = {
      "=": 1,
      "<>": 1,
      "<": 1,
      ">": 1,
      "<=": 1,
      ">=": 1,
      "&": 2,
      "+": 3,
      "-": 3,
      "*": 4,
      "/": 4,
      "^": 5,
    };
  function ex(min) {
    let l = un();
    for (;;) {
      const t = pk();
      if (!t || !t[8] || !(t[8] in PR) || PR[t[8]] < min) break;
      p++;
      l = ["b", t[8], l, ex(PR[t[8]] + 1)];
    }
    return l;
  }
  function un() {
    if (isO("-")) {
      p++;
      return ["u", un()];
    }
    return pr();
  }
  function pr() {
    const t = T[p++];
    if (!t) throw Error("#NAME?");
    if (t[1]) return ["n", +t[1]];
    if (t[2] !== undefined) return ["n", t[2].replace(/""/g, '"')];
    if (t[3]) return ["e"];
    if (t[5])
      return [
        "r",
        t[4] ? t[4].slice(0, -1).replace(/^'|'$/g, "") : null,
        t[5].replace(/\$/g, ""),
        t[6] && t[6].replace(/\$/g, ""),
      ];
    if (t[7]) {
      const u = t[7].toUpperCase();
      if (isO("(")) {
        p++;
        const a = [];
        if (!isO(")")) {
          do a.push(ex(1));
          while (isO(",") && ++p);
        }
        if (!isO(")")) throw Error("#NAME?");
        p++;
        return ["f", u, a];
      }
      if (u === "TRUE" || u === "FALSE") return ["n", u === "TRUE"];
      const nm = workbook && workbook.names && workbook.names[u];
      if (nm) {
        if (nm.ref.includes("#REF")) return ["e"];
        const q = nm.ref.split(":");
        return ["r", nm.sh, q[0], q[1]];
      }
      throw Error("#NAME?");
    }
    if (t[8] === "(") {
      const e = ex(1);
      if (!isO(")")) throw Error("#NAME?");
      p++;
      return e;
    }
    throw Error("#NAME?");
  }
  const r = ex(1);
  if (p < T.length) throw Error("#NAME?");
  return r;
}
let workbook,
  activeSheetIndex = 0,
  calcCache = {};
const evalStack = new Set(),
  activeSheet = () => workbook.sheets[activeSheetIndex],
  findSheet = (n) => workbook.sheets.find((s) => s.name.toLowerCase() === n.toLowerCase());
const parseAddress = (a) => {
  const m = /^([A-Z]+)(\d+)$/i.exec(a);
  return [colIndex(m[1]), +m[2]];
};
const toNumber = (v) => {
  if (Array.isArray(v)) v = v.flat()[0];
  const x = v === "" ? 0 : +v;
  if (isNaN(x)) throw Error("#VALUE!");
  return x;
};
function cellValue(sh, k) {
  const raw = sh.d[k];
  if (raw == null || raw === "") return "";
  if (raw[0] !== "=")
    return /^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?$/i.test(raw.trim())
      ? +raw
      : /^(true|false)$/i.test(raw)
        ? raw.toLowerCase() === "true"
        : raw;
  const id = sh.name + "!" + k;
  if (calcCache[id] !== undefined) {
    if (calcCache[id] instanceof Error) throw calcCache[id];
    return calcCache[id];
  }
  if (evalStack.has(id)) throw Error("#CIRC!");
  evalStack.add(id);
  try {
    return (calcCache[id] = evaluate(parseFormula(raw.slice(1)), sh));
  } catch (e) {
    calcCache[id] = e.message[0] === "#" ? e : Error("#VALUE!");
    throw calcCache[id];
  } finally {
    evalStack.delete(id);
  }
}
function applyOperator(o, l, r) {
  if (o === "&") return String(l) + String(r);
  if ("+-*/^".includes(o)) {
    l = toNumber(l);
    r = toNumber(r);
    if (o === "/" && r === 0) throw Error("#DIV/0!");
    return o === "+" ? l + r : o === "-" ? l - r : o === "*" ? l * r : o === "/" ? l / r : Math.pow(l, r);
  }
  const both = typeof l === "number" && typeof r === "number",
    a = both ? l : String(l).toLowerCase(),
    b = both ? r : String(r).toLowerCase();
  return {
    "=": a === b,
    "<>": a !== b,
    "<": a < b,
    ">": a > b,
    "<=": a <= b,
    ">=": a >= b,
  }[o];
}
function evaluate(n, sh) {
  switch (n[0]) {
    case "n":
      return n[1];
    case "e":
      throw Error("#REF!");
    case "u":
      return -toNumber(evaluate(n[1], sh));
    case "b":
      return applyOperator(n[1], evaluate(n[2], sh), evaluate(n[3], sh));
    case "r": {
      const s = n[1] ? findSheet(n[1]) : sh;
      if (!s) throw Error("#REF!");
      const [c1, r1] = parseAddress(n[2]);
      if (!n[3]) {
        if (c1 >= NUM_COLS || r1 > NUM_ROWS || r1 < 1) throw Error("#REF!");
        return cellValue(s, n[2].toUpperCase());
      }
      const [c2, r2] = parseAddress(n[3]),
        o = [];
      for (let r = Math.min(r1, r2); r <= Math.max(r1, r2); r++) {
        const w = [];
        for (let c = Math.min(c1, c2); c <= Math.max(c1, c2); c++)
          w.push(c < NUM_COLS && r <= NUM_ROWS ? cellValue(s, colLetter(c) + r) : "");
        o.push(w);
      }
      return o;
    }
    case "f": {
      if (n[1] === "IFERROR") {
        try {
          return evaluate(n[2][0], sh);
        } catch (e) {
          return n[2][1] ? evaluate(n[2][1], sh) : "";
        }
      }
      if (n[1] === "IF") {
        const a = n[2];
        return evaluate(a[0], sh) ? evaluate(a[1], sh) : a[2] ? evaluate(a[2], sh) : false;
      }
      const f = FUNCTIONS[n[1]];
      if (!f) throw Error("#NAME?");
      return f(...n[2].map((a) => evaluate(a, sh)));
    }
  }
}
const flatten = (a) => (Array.isArray(a) ? a.flat() : [a]),
  sumOf = (a) => a.reduce((x, y) => x + y, 0),
  numbersIn = (a) =>
    a.flatMap((x) => (Array.isArray(x) ? x.flat().filter((y) => typeof y === "number") : [toNumber(x)]));
const criteriaTest = (c) => {
  if (typeof c !== "string") return (v) => v === c;
  const m = /^(<>|<=|>=|=|<|>)?(.*)$/.exec(c),
    o = m[1] || "=",
    x = m[2],
    n = x !== "" && !isNaN(x) ? +x : null;
  return (v) => {
    if (n !== null && typeof v === "number")
      return {
        "=": v === n,
        "<>": v !== n,
        "<": v < n,
        ">": v > n,
        "<=": v <= n,
        ">=": v >= n,
      }[o];
    const a = String(v).toLowerCase(),
      b = x.toLowerCase();
    return o === "=" ? a === b : o === "<>" ? a !== b : false;
  };
};
const equalsIgnoreCase = (a, b) => String(a).toLowerCase() === String(b).toLowerCase();
const FUNCTIONS = {
  SUM: (...a) => sumOf(numbersIn(a)),
  AVERAGE: (...a) => {
    const n = numbersIn(a);
    if (!n.length) throw Error("#DIV/0!");
    return sumOf(n) / n.length;
  },
  MIN: (...a) => Math.min(...numbersIn(a)),
  MAX: (...a) => Math.max(...numbersIn(a)),
  COUNT: (...a) => numbersIn(a).length,
  COUNTA: (...a) => a.flatMap(flatten).filter((x) => x !== "").length,
  SUMIF: (r, c, s) => {
    const R = flatten(r),
      S = flatten(s === undefined ? r : s),
      f = criteriaTest(c);
    return sumOf(R.map((v, i) => (f(v) && typeof S[i] === "number" ? S[i] : 0)));
  },
  COUNTIF: (r, c) => flatten(r).filter(criteriaTest(c)).length,
  AVERAGEIF: (r, c, s) => {
    const R = flatten(r),
      S = flatten(s === undefined ? r : s),
      f = criteriaTest(c),
      v = S.filter((x, i) => f(R[i]) && typeof x === "number");
    if (!v.length) throw Error("#DIV/0!");
    return sumOf(v) / v.length;
  },
  VLOOKUP: (v, t, c, ap = true) => {
    const k = toNumber(c);
    if (!Array.isArray(t) || k < 1 || k > t[0].length) throw Error("#REF!");
    let row;
    if (ap === false || ap === 0) row = t.find((r) => equalsIgnoreCase(r[0], v));
    else for (const r of t) if (r[0] <= v) row = r;
    if (!row) throw Error("#N/A");
    return row[k - 1];
  },
  XLOOKUP: (v, l, r, nf) => {
    const i = flatten(l).findIndex((x) => equalsIgnoreCase(x, v));
    if (i < 0) {
      if (nf !== undefined) return nf;
      throw Error("#N/A");
    }
    return flatten(r)[i];
  },
  LEFT: (s, n = 1) => String(s).slice(0, toNumber(n)),
  RIGHT: (s, n = 1) => {
    n = toNumber(n);
    return n ? String(s).slice(-n) : "";
  },
  MID: (s, a, n) => String(s).substr(toNumber(a) - 1, toNumber(n)),
  LEN: (s) => String(s).length,
  UPPER: (s) => String(s).toUpperCase(),
  LOWER: (s) => String(s).toLowerCase(),
  TRIM: (s) => String(s).trim().replace(/\s+/g, " "),
  CONCAT: (...a) => a.flatMap(flatten).join(""),
  ROUND: (x, d = 0) => {
    const m = 10 ** toNumber(d);
    return Math.round(toNumber(x) * m) / m;
  },
  ABS: (x) => Math.abs(toNumber(x)),
  AND: (...a) => a.flatMap(flatten).every(Boolean),
  OR: (...a) => a.flatMap(flatten).some(Boolean),
  NOT: (x) => !x,
};
/* structural edit applied to the active sheet; every formula in every sheet is rewritten */
function applyStructureChange(axis, at, n) {
  const es = activeSheet();
  for (const sh of workbook.sheets) {
    const nd = {},
      nf = {},
      own = sh === es;
    const mv = (k) => {
      if (!own) return k;
      const m = /^([A-Z]+)(\d+)$/.exec(k);
      let a = axis === "r" ? +m[2] : colIndex(m[1]) + 1;
      if (n > 0) {
        if (a >= at) a += n;
      } else {
        const e = at - n - 1;
        if (a >= at && a <= e) return null;
        if (a > e) a += n;
      }
      const c = axis === "c" ? a - 1 : colIndex(m[1]),
        r = axis === "r" ? a : +m[2];
      return c < NUM_COLS && r <= NUM_ROWS ? colLetter(c) + r : null;
    };
    for (const k in sh.d) {
      let v = sh.d[k];
      if (v[0] === "=") v = adjustFormula(v, sh.name, es.name, axis, at, n);
      const nk = mv(k);
      if (nk) nd[nk] = v;
    }
    for (const k in sh.f) {
      const nk = mv(k);
      if (nk) nf[nk] = sh.f[k];
    }
    sh.d = nd;
    sh.f = nf;
    if (own && sh.mg) sh.mg = adjustMerges(sh.mg, axis, at, n);
  }
  if (workbook.names)
    for (const k in workbook.names) {
      const q = workbook.names[k];
      if (q.sh === es.name) q.ref = adjustFormula("=" + q.ref, q.sh, es.name, axis, at, n).slice(1);
    }
  calcCache = {};
}
const createSampleWorkbook = () => {
  const D = [
      ["ID", "Name", "Dept", "City", "Salary", "Marks"],
      [101, "Rahul Verma", "HR", "Indore", 32000, 72],
      [102, "Priya Sharma", "Finance", "Bhopal", 41000, 38],
      [103, "Amit Patel", "IT", "Indore", 55000, 85],
      [104, "Neha Singh", "HR", "Satna", 28000, 40],
      [105, "Rohit Yadav", "Sales", "Jabalpur", 36000, 55],
      [106, "Sneha Joshi", "IT", "Indore", 62000, 91],
      [107, "Vikram Rao", "Finance", "Indore", 47000, 33],
      [108, "Anjali Mishra", "HR", "Indore", 30000, 64],
    ],
    d = {},
    f = {};
  D.forEach((r, i) => r.forEach((v, j) => (d[colLetter(j) + (i + 1)] = String(v))));
  D[0].forEach(
    (_, j) =>
      (f[colLetter(j) + 1] = {
        b: 1,
      }),
  );
  Object.assign(d, {
    A11: "Total salary",
    E11: "=SUM(E2:E9)",
    A12: "HR salary",
    E12: '=SUMIF(C2:C9,"HR",E2:E9)',
    A13: "Lookup 106",
    E13: "=VLOOKUP(106,A2:F9,2,FALSE)",
    G1: "Result",
    G2: '=IF(F2>=40,"Pass","Fail")',
  });
  f.A11 = {
    b: 1,
  };
  return {
    sheets: [
      {
        name: "Sheet1",
        d,
        f,
      },
    ],
  };
};
