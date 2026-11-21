/* progress.js — safe, versioned progress storage (localStorage only, no server) */
const PROGRESS_KEY = "lw-progress-v1", PROGRESS_OLD_KEY = "lw-pg";
let PGX = {};                       // practice exercises finished: {"0":1,"2":1}

/* Read progress. Never trusts stored data: unknown ids and wrong types are dropped,
   broken JSON falls back to "no progress" instead of crashing the site. */
function progressLoad() {
  const done = {}; PGX = {};
  try {
    let src = null;
    const stored = localStorage.getItem(PROGRESS_KEY);
    if (stored) src = JSON.parse(stored);
    else { const old = localStorage.getItem(PROGRESS_OLD_KEY); if (old) src = { done: JSON.parse(old) }; }
    if (src && typeof src === "object") {
      const valid = new Set(FL.map(x => "t-" + x[0] + "-" + x[1]));
      const d = src.done && typeof src.done === "object" ? src.done : {};
      for (const k of Object.keys(d)) if (valid.has(k) && d[k]) done[k] = 1;
      const e = src.ex && typeof src.ex === "object" ? src.ex : {};
      for (const k of Object.keys(e)) if (/^[0-3]$/.test(k) && e[k]) PGX[k] = 1;
    }
  } catch (err) { for (const k in done) delete done[k]; PGX = {}; }
  return done;
}
function progressSave() {
  try { localStorage.setItem(PROGRESS_KEY, JSON.stringify({ v: 1, done: PG, ex: PGX, t: Date.now() })); } catch (err) {}
}
const exDone = () => Object.keys(PGX).length;
const pgCount = () => Object.keys(PG).filter(k => PG[k]).length;

/* header pill: always visible "n/112 · p%" */
function pillUpdate() {
  const p = document.getElementById("pgpill"); if (!p) return;
  const n = pgCount(), tot = FL.length, pc = Math.round(n / tot * 100);
  p.setAttribute("aria-label", t("pgl") + ": " + n + "/" + tot + " (" + pc + "%)");
  p.innerHTML = '<span class="pb"><i style="width:' + pc + '%"></i></span><b>' + n + "/" + tot + " · " + pc + "%</b>";
}
function pillMount() {
  const nav = document.querySelector("#hd nav"); if (!nav) return;
  let p = document.getElementById("pgpill");
  if (!p) { p = document.createElement("a"); p.id = "pgpill"; p.className = "pgpill"; p.href = "#courses"; }
  nav.insertAdjacentElement("afterend", p); pillUpdate();
}

/* called once from main.js after every script has loaded */
function progressInit() {
  Object.assign(T.en, { mark: "✓ Mark as complete", done: "Completed", exr: "Practice exercises", rst: "Reset progress", rst2: "Click again to confirm", pgl: "Learning progress" });
  Object.assign(T.hi, { mark: "✓ पूरा हुआ चिह्नित करें", done: "पूरा हुआ", exr: "प्रैक्टिस अभ्यास", rst: "प्रगति रीसेट करें", rst2: "पक्का करने के लिए फिर दबाएँ", pgl: "सीखने की प्रगति" });

  const baseHead = head;   head   = function () { baseHead(); pillMount(); };
  const baseMark = pgMark; pgMark = function (id) { baseMark(id); pillUpdate(); };
  const baseCheck = check; check  = function () {            // practice finished correctly -> save it
    baseCheck();
    const box = document.getElementById("exbox");
    if (!box || box.textContent.indexOf("✅") < 0) return;
    if (cur === 4) { PG[location.hash.slice(1)] = 1; progressSave(); pgMark(location.hash.slice(1)); }
    else if (cur >= 0 && cur < 4) { PGX[cur] = 1; progressSave(); }
    pillUpdate();
  };

  /* another browser tab changed progress -> follow it */
  addEventListener("storage", e => {
    if (e.key !== PROGRESS_KEY) return;
    const fresh = progressLoad();
    for (const k in PG) delete PG[k];
    Object.assign(PG, fresh);
    pillUpdate();
    document.querySelectorAll(".tside a").forEach(a => {
      const id = a.getAttribute("href").slice(1);
      a.textContent = (PG[id] ? "✓ " : "") + a.textContent.replace(/^✓ /, "");
    });
    const b = document.querySelector("[data-pg]");
    if (b) b.textContent = PG[b.dataset.pg] ? "✓ " + t("done") : t("mark");
  });

  /* reset needs two clicks so nobody loses progress by accident */
  document.addEventListener("click", e => {
    const b = e.target.closest && e.target.closest("[data-pgreset]"); if (!b) return;
    if (!b.dataset.arm) {
      b.dataset.arm = "1"; b.textContent = t("rst2");
      setTimeout(() => { if (b.isConnected) { delete b.dataset.arm; b.textContent = t("rst"); } }, 4000);
      return;
    }
    for (const k in PG) delete PG[k];
    PGX = {}; progressSave(); render();
  });
}
