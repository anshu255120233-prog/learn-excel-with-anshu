/**
 * simulator-main.js
 * Startup: sizes the app to the visible viewport (mobile keyboard), loads the workbook and draws the grid.
 *
 * Learn Excel with Anshu: Practical Simulator. Load order is set in simulator.html;
 * these are plain scripts that share one global scope.
 */

/* virtual keyboard: size the app to the visible viewport and keep the active cell in view */
/* Size the app to the visible area. The on-screen keyboard shrinks the visual viewport at scale 1;
   when the page is pinch-zoomed (or shown in "desktop site" mode) keep the full layout height instead. */
function fitToVisualViewport() {
  const v = window.visualViewport,
    h = v && Math.abs(v.scale - 1) < 0.02 ? v.height : innerHeight;
  document.documentElement.style.setProperty("--vh", h + "px");
  if (isEditing || document.activeElement === formulaInput)
    setTimeout(() => scrollCellIntoView(selection.ar, selection.ac), 50);
}
if (window.visualViewport) {
  visualViewport.addEventListener("resize", fitToVisualViewport);
  visualViewport.addEventListener("scroll", () => {
    if (scrollY) scrollTo(0, 0);
  });
}
addEventListener("resize", fitToVisualViewport);
addEventListener("orientationchange", () => setTimeout(fitToVisualViewport, 250));
fitToVisualViewport();
addEventListener("pagehide", () => saveWorkbook(1));
document.addEventListener("visibilitychange", () => {
  if (document.hidden) saveWorkbook(1);
});
try {
  const t = localStorage.getItem("lw-theme");
  if (t) document.documentElement.dataset.theme = t;
  if (localStorage.getItem("lw-lang") === "hi") {
    qs("#exl").textContent = "बाहर निकलें";
    qs("#exit").title = "पाठों पर वापस जाएँ";
  }
} catch (e) {}
loadWorkbook();
buildGrid();
renderSheetTabs();
selectRange(1, 0);
renderGrid();
gridScroller.focus({
  preventScroll: true,
});
