/* Warp Drive Home · Runtime
 * Theme: stored preference > prefers-color-scheme (live OS sync when no manual pref).
 * Language: stored preference, default English (differs from cmx-mega-sheet which defaults to browser zh).
 * localStorage keys: wd-theme / wd-lang
 */
(function () {
  var LS_THEME = "wd-theme", LS_LANG = "wd-lang";
  var root = document.documentElement;
  var manualTheme = false; // true once the user clicks the toggle

  // ── Initial theme: stored > prefers-color-scheme ──
  var stored = localStorage.getItem(LS_THEME);
  var sysDark = window.matchMedia && window.matchMedia("(prefers-color-scheme: dark)").matches;
  var theme = stored || (sysDark ? "dark" : "light");
  if (stored) manualTheme = true;
  root.setAttribute("data-theme", theme);

  // ── Live OS theme sync (only when no manual pref) ──
  if (window.matchMedia) {
    window.matchMedia("(prefers-color-scheme: dark)").addEventListener("change", function (e) {
      if (!manualTheme) {
        theme = e.matches ? "dark" : "light";
        root.setAttribute("data-theme", theme);
        applyI18n();
      }
    });
  }

  // ── Initial language: stored > default EN ──
  var lang = localStorage.getItem(LS_LANG) || "en";
  root.setAttribute("data-lang", lang);

  function applyI18n() {
    var dict = (window.WD_I18N && window.WD_I18N[lang]) || {};
    document.querySelectorAll("[data-i18n]").forEach(function (el) {
      var k = el.getAttribute("data-i18n");
      if (dict[k] != null) el.textContent = dict[k];
    });
    document.querySelectorAll("[data-lang-label]").forEach(function (el) {
      el.textContent = lang === "zh" ? "EN" : "中";
    });
    document.querySelectorAll("[data-theme-icon]").forEach(function (el) {
      el.textContent = root.getAttribute("data-theme") === "dark" ? "☀️" : "🌙";
    });
    root.setAttribute("lang", lang === "zh" ? "zh-CN" : "en");
  }

  window.wdToggleTheme = function () {
    theme = root.getAttribute("data-theme") === "dark" ? "light" : "dark";
    root.setAttribute("data-theme", theme);
    localStorage.setItem(LS_THEME, theme);
    manualTheme = true;
    applyI18n();
  };

  window.wdToggleLang = function () {
    lang = lang === "zh" ? "en" : "zh";
    root.setAttribute("data-lang", lang);
    localStorage.setItem(LS_LANG, lang);
    applyI18n();
  };

  window.wdToggleMenu = function () {
    var links = document.getElementById("navLinks");
    if (links) links.classList.toggle("open");
  };

  // ── Reveal on scroll ──
  function initReveal() {
    var items = document.querySelectorAll(".reveal");
    if (!("IntersectionObserver" in window)) {
      items.forEach(function (i) { i.classList.add("in"); });
      return;
    }
    var io = new IntersectionObserver(function (entries) {
      entries.forEach(function (e) {
        if (e.isIntersecting) { e.target.classList.add("in"); io.unobserve(e.target); }
      });
    }, { threshold: 0.10 });
    items.forEach(function (i) { io.observe(i); });
  }

  // ── Count-up numbers (data-count, optional data-suffix) ──
  function initCount() {
    if (!("IntersectionObserver" in window)) return;
    var io = new IntersectionObserver(function (entries) {
      entries.forEach(function (e) {
        if (!e.isIntersecting) return;
        var el = e.target;
        var target = parseFloat(el.getAttribute("data-count"));
        var suffix = el.getAttribute("data-suffix") || "";
        var t0 = null, dur = 1100;
        (function step(ts) {
          if (!t0) t0 = ts;
          var p = Math.min((ts - t0) / dur, 1), ease = 1 - Math.pow(1 - p, 3);
          el.textContent = Math.round(target * ease) + suffix;
          if (p < 1) requestAnimationFrame(step);
        })(performance.now());
        io.unobserve(el);
      });
    }, { threshold: 0.5 });
    document.querySelectorAll("[data-count]").forEach(function (n) { io.observe(n); });
  }

  document.addEventListener("DOMContentLoaded", function () {
    applyI18n();
    initReveal();
    initCount();
  });
})();
