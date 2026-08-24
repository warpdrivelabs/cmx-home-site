# Warp Drive Home

> **CMX 平台聚合站点** — 元数据驱动企业平台的门面网站。
> Aggregation site for the metadata-driven **CMX platform**.
>
> 🌐 [cmx-home-site.pages.dev](https://cmx-home-site.pages.dev) · Cloudflare Pages

纯静态、零构建的多页 hub：把 [presentation 单仓](../README.md)（前端 monorepo + Rust 微服务矩阵 + 电子表格三引擎）聚合成一个精致、科技感、中英双语、明暗自适应的展示站。
A pure-static, build-step-free multi-page hub that aggregates the whole platform — the framework-free
front-end, the Rust microservice fleet, and the spreadsheet trio — into one refined, bilingual,
light/dark showcase.

---

## 页面 · Pages

| 文件 | 页面 | 内容 |
|---|---|---|
| `index.html` | **Home** · 首页 | 品牌 hero + warp-drive 动效 + count-up 统计 + 五支柱卡片 + 后端服务矩阵入口 |
| `platform.html` | **Platform** · 平台总览 | 元数据驱动理念、前端 ↔ 后端架构图、前端 monorepo 四件套 |
| `services.html` | **Services** · 后端服务 | Rust 微服务矩阵（6 服务 + 端口图）、`cmx-container` 公用库、metaKind 五元分类学、共享装配核不变式 |
| `components.html` | **Components** · 组件库 | 35 个框架无关 Web Components，按族群分组，附真实元素标签 |
| `spreadsheet.html` | **Spreadsheet** · 电子表格 | 三引擎（cmx-megasheet / cmx-rust-sheet / cmx-sheetwright）、共享不变式、快速上手 |
| `cmx-mega-sheet/` | **Megasheet Docs** | 既有的 megasheet 组件子站（在线文档与演示），由 hub 深链进入 |

### 后端服务矩阵 · The service fleet（`services.html`）

| 服务 | bin | 端口 | crate |
|---|---|---|---|
| `cmx-portalservice` | `cmx-portal-server` | :8080 | 2 |
| `cmx-flowengine` | `cmx-flow-server` | :8091 | 12 |
| `cmx-report` | `cmx-rpt-server` | :8092 | 7 |
| `cmx-model` | `model-server` | :8093 | 11 |
| `cmx-rulesengine` | `rule-server` | :8094 | 6 |
| `cmx-mdm` | `mdm-server` | :8095 | 4 |
| `cmx-container` | *(公用库，无 server bin)* | — | 54 |

---

## 设计契约 · Design contract

- **中英双语，默认英文** — 长文用 `data-lang-en` / `data-lang-zh` 配对块（CSS 翻转，两语都在 DOM 里）；短串用 `data-i18n` 字典（`assets/js/i18n.js`）。默认 `en`，切换持久化到 `localStorage["wd-lang"]`。
- **明暗主题，默认跟随系统** — `stored > prefers-color-scheme`；无手动偏好时随 OS 实时切换。持久化到 `localStorage["wd-theme"]`。
- **零构建 / 零运行时依赖** — 纯 HTML/CSS/JS，无打包步骤；`prefers-reduced-motion` 下停用所有动效。
- **单一设计系统** — 品牌渐变 `#4f7cff → #7c5cff → #23d5c8`，玻璃拟态、网格背景 + 漂浮光球、reveal-on-scroll、count-up，全部集中在 `assets/css/site.css`（CSS 变量单一真相）。
- **图标 / 品牌** — `cmx-logo.png` 作 favicon、导航 brand-mark、hero warp 环。

---

## 目录 · Layout

```
cmx-home-site/
├── index.html  platform.html  services.html  components.html  spreadsheet.html
├── assets/
│   ├── css/site.css      设计系统（主题变量 · 组件 · i18n 翻转 · 响应式 · 动效）
│   ├── js/i18n.js        双语字典（en / zh）
│   ├── js/site.js        主题/语言/reveal/count-up/移动菜单 运行时
│   └── icons/cmx-logo.png
└── cmx-mega-sheet/       既有 megasheet 组件子站（独立资产）
```

---

## 本地预览 · Preview

```bash
cd cmx-home-site
python3 -m http.server 8123
# → http://127.0.0.1:8123
```

首次加载（清空 localStorage）：**语言显示英文**、**主题跟随系统**。切换按钮后刷新，偏好持久化。
First load with cleared storage: **English**, **theme follows the OS**. Toggle + reload → preferences persist.

---

## 部署 · Deploy (Cloudflare Pages)

站点直传到 Cloudflare Pages（org `warpdrivelabs`）。`package.json` / `package-lock.json` / `.wrangler/`
是本地 wrangler 脚手架，**已 gitignore、非站点内容**；`.html` 与 `assets/` 正常入库。

```bash
# 直传当前目录（须先在 Pages 侧 create 项目）
npx wrangler pages deploy . --project-name cmx-home-site
```

> 首次部署出现 522 属 Cloudflare 边缘冷启动，非站点故障，稍后自愈。

---

## 校验 · Verify

```bash
# 各页 data-lang-en / data-lang-zh 配对是否平衡、nav / favicon 是否齐全
for f in *.html; do
  printf "%-18s en=%s zh=%s\n" "$f" \
    "$(grep -o 'data-lang-en' "$f" | wc -l)" \
    "$(grep -o 'data-lang-zh' "$f" | wc -l)"
done

# i18n 字典 en/zh 键对齐
node -e "global.window={};require('./assets/js/i18n.js');const e=window.WD_I18N.en,z=window.WD_I18N.zh;console.log('en',Object.keys(e).length,'zh',Object.keys(z).length)"
```

---

© 2026 CMX Platform · Apache-2.0 · Metadata-driven · Framework-free Web Components · Zero runtime deps
