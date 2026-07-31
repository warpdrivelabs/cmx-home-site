/* cmx-megasheet 站点 · 交互运行时
 * 主题（light/dark）· 语言（zh/en）· 滚动进入 · 数字滚动 · 移动菜单。
 * 状态存 localStorage：cmx-ms-theme / cmx-ms-lang。
 */
(function () {
  var LS_THEME = "cmx-ms-theme", LS_LANG = "cmx-ms-lang";
  var root = document.documentElement;

  // ── 初始主题：存储 > 系统偏好 ──
  var theme = localStorage.getItem(LS_THEME);
  if (!theme) theme = window.matchMedia && window.matchMedia("(prefers-color-scheme: dark)").matches ? "dark" : "light";
  root.setAttribute("data-theme", theme);

  // ── 初始语言：存储 > 浏览器语言 ──
  var lang = localStorage.getItem(LS_LANG);
  if (!lang) lang = (navigator.language || "zh").toLowerCase().indexOf("zh") === 0 ? "zh" : "en";
  root.setAttribute("data-lang", lang);

  function applyI18n() {
    var dict = (window.CMX_I18N && window.CMX_I18N[lang]) || {};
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

  window.cmxToggleTheme = function () {
    theme = root.getAttribute("data-theme") === "dark" ? "light" : "dark";
    root.setAttribute("data-theme", theme);
    localStorage.setItem(LS_THEME, theme);
    applyI18n();
    // 若页面内嵌 <cmx-megasheet>，同步其主题
    document.querySelectorAll("cmx-megasheet").forEach(function (el) {
      if (typeof el.setTheme === "function") el.setTheme(theme);
    });
  };

  window.cmxToggleLang = function () {
    lang = lang === "zh" ? "en" : "zh";
    root.setAttribute("data-lang", lang);
    localStorage.setItem(LS_LANG, lang);
    applyI18n();
  };

  window.cmxToggleMenu = function () {
    var links = document.getElementById("navLinks");
    if (links) links.classList.toggle("open");
  };

  // ── 滚动进入动画 ──
  function initReveal() {
    var items = document.querySelectorAll(".reveal");
    if (!("IntersectionObserver" in window)) { items.forEach(function (i) { i.classList.add("in"); }); return; }
    var io = new IntersectionObserver(function (entries) {
      entries.forEach(function (e) { if (e.isIntersecting) { e.target.classList.add("in"); io.unobserve(e.target); } });
    }, { threshold: 0.12 });
    items.forEach(function (i) { io.observe(i); });
  }

  // ── 数字滚动（data-count / data-suffix）──
  function initCount() {
    var nums = document.querySelectorAll("[data-count]");
    if (!("IntersectionObserver" in window)) return;
    var io = new IntersectionObserver(function (entries) {
      entries.forEach(function (e) {
        if (!e.isIntersecting) return;
        var el = e.target, target = parseFloat(el.getAttribute("data-count")), suffix = el.getAttribute("data-suffix") || "";
        var t0 = null, dur = 1100;
        function step(ts) {
          if (!t0) t0 = ts;
          var p = Math.min((ts - t0) / dur, 1), ease = 1 - Math.pow(1 - p, 3);
          el.textContent = Math.round(target * ease) + suffix;
          if (p < 1) requestAnimationFrame(step);
        }
        requestAnimationFrame(step);
        io.unobserve(el);
      });
    }, { threshold: 0.5 });
    nums.forEach(function (n) { io.observe(n); });
  }

  document.addEventListener("DOMContentLoaded", function () {
    applyI18n();
    initReveal();
    initCount();
  });
})();
