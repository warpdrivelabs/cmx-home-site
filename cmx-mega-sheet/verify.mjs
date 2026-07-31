/* 站点验证：4 个 chrome 页面（console 错误 / i18n / 主题 / 实时嵌入）+ 抽样 demo 自检。
 * 用法：node verify.mjs <baseURL>  （从 /Users/nanomesh 解析 playwright）
 */
import pw from "/Users/nanomesh/node_modules/playwright/index.js";
const { chromium } = pw;

const BASE = process.argv[2] || "http://127.0.0.1:8770/cmx-mega-sheet";
const browser = await chromium.launch({ channel: "chrome" });
let fail = 0;
const log = (ok, msg) => { console.log((ok ? "  ✓ " : "  ✗ ") + msg); if (!ok) fail++; };

async function newPage() {
  const p = await browser.newPage();
  const errs = [];
  // 忽略 favicon 探测的 404：浏览器在解析页面 <link rel=icon> 之前就先探一次 /favicon.ico，
  // 只有每次 launch 的首个页面会撞上（后续页面走负缓存）——是 Playwright 测试假象，非站点缺陷。
  const isFaviconNoise = (t) => /favicon\.ico/i.test(t) || /Failed to load resource.*404/i.test(t);
  p.on("console", (m) => { if (m.type() === "error" && !isFaviconNoise(m.text())) errs.push(m.text()); });
  p.on("pageerror", (e) => errs.push(String(e)));
  return { p, errs };
}

// 预热一次：吃掉首页面的 favicon 探测 404，使后续断言干净。
{
  const { p } = await newPage();
  await p.goto(`${BASE}/index.html`, { waitUntil: "domcontentloaded" }).catch(() => {});
  await p.close();
}

// ── 1. 四个 chrome 页面 ──
for (const [name, path] of [["index", "index.html"], ["design", "design.html"], ["usage", "usage.html"], ["demos", "demos.html"]]) {
  console.log(`\n[${name}] ${BASE}/${path}`);
  const { p, errs } = await newPage();
  await p.goto(`${BASE}/${path}`, { waitUntil: "networkidle" });
  await p.waitForTimeout(500);

  // 标题 + 导航存在
  log((await p.locator(".nav .brand").count()) === 1, "nav 存在");
  // 默认 zh：EN 按钮可见
  const langLabel = await p.locator("[data-lang-label]").first().textContent();
  log(langLabel.trim() === "EN", `语言按钮初始为 EN（当前 ${langLabel.trim()}）`);
  // 切主题
  const beforeTheme = await p.getAttribute("html", "data-theme");
  await p.locator(".nav-tools .icon-btn").nth(1).click();
  await p.waitForTimeout(150);
  const afterTheme = await p.getAttribute("html", "data-theme");
  log(beforeTheme !== afterTheme, `主题切换 ${beforeTheme}→${afterTheme}`);
  // 切语言 → 中文块出现英文
  await p.locator(".lang-btn").first().click();
  await p.waitForTimeout(150);
  const langAfter = await p.getAttribute("html", "data-lang");
  log(langAfter === "en", `语言切换 → ${langAfter}`);

  // 页面特有断言
  if (name === "index" || name === "usage") {
    const cnt = await p.locator("cmx-megasheet canvas").count();
    log(cnt >= 1, `实时嵌入 <cmx-megasheet> 渲染出 canvas（${cnt}）`);
  }
  if (name === "demos") {
    const cards = await p.locator(".demo-card").count();
    log(cards === 26, `演示卡片 26 张（当前 ${cards}）`);
  }
  if (name === "design") {
    const rows = await p.locator("#ms-body tr").count();
    log(rows === 26, `里程碑表 26 行（当前 ${rows}）`);
  }
  log(errs.length === 0, `零 console/page 错误` + (errs.length ? " → " + errs.slice(0, 3).join(" | ") : ""));
  await p.close();
}

// ── 2. 抽样 demo 自检（真跑引擎断言）──
for (const id of ["m0", "m8", "m16", "m99"]) {
  console.log(`\n[demo ${id}] 自检`);
  const { p, errs } = await newPage();
  await p.goto(`${BASE}/demos/demo_${id}.html`, { waitUntil: "networkidle" });
  // 等 __DEMO_RESULT__
  let r = null;
  for (let i = 0; i < 60 && !r; i++) { r = await p.evaluate(() => window.__DEMO_RESULT__); if (!r) await p.waitForTimeout(150); }
  if (r) log(r.allOk, `${id} 自检 ${r.passed}/${r.total}` + (r.allOk ? " 全通过" : " 有失败"));
  else log(false, `${id} 自检未产出结果（超时）`);
  log(errs.length === 0, `${id} 零 console 错误` + (errs.length ? " → " + errs.slice(0, 2).join(" | ") : ""));
  await p.close();
}

await browser.close();
console.log(`\n${fail === 0 ? "✅ 全部通过" : "❌ " + fail + " 项失败"}`);
process.exit(fail === 0 ? 0 : 1);
