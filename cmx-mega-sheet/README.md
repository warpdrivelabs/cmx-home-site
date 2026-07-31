# cmx-megasheet · Home Site

cmx-megasheet 的组件 home 站点：详细方案说明、详细使用说明、全部可运行演示案例。
纯静态、零构建、双语（中/英）、双主题（light/dark）——直接用浏览器打开 `index.html`。

## 页面

| 页面 | 内容 |
|------|------|
| `index.html` | 首页 · hero · 统计 · 信条 · **实时嵌入的真 `<cmx-megasheet>`** |
| `design.html` | 详细方案说明 · 五层架构 · 六条不变式 · 公式引擎 · IO 格式 · M0–M26 路线图 |
| `usage.html` | 详细使用说明 · 安装 · 组件/库两种用法 · API · 公式 · 事件 · **可现场编辑的 playground** |
| `demos.html` | 全部 26 个可运行演示画廊 · 分「地基/补全/增强」三区 · 「预热全部自检」 |

## 可运行演示

`demos/` 目录是从 `cmx-mega-sheet/demo/` **原样拷贝**的运行时——每个 `demo_mN.html`
都是一枚真的 `<cmx-megasheet>` 元素铺真数据，侧栏「自检」在真浏览器内跑与 `verify-mN` 同源的断言。

```
demos/
├── megasheet.global.js   # 引擎 IIFE bundle（globalThis.CmxMegaSheet，含 <cmx-megasheet> 注册）· 已 minify 331K
├── demo_shared.js/.css   # 演示页共享骨架（runDemo 运行时）
├── demo_actions.js       # 交互动作工具栏
├── demo_m0.html … m99    # 26 个里程碑演示页
└── specs/spec-mN.js      # 每页的铺数据 + 自检断言
```

> 更新演示：重新拷贝 `cmx-mega-sheet/demo/{megasheet.global.js,demo_shared.*,demo_actions.js,demo_m*.html,specs/*}` 即可。
> 引擎源码改动后，先在 cmx-mega-sheet 重建 IIFE bundle 再拷回。

### 引擎 bundle 已压缩（minify）

站点里的 `demos/megasheet.global.js` 是 **minify 版**（331K，源产物 626K，−47%）——功能与未压缩版逐字节等价（26 个 demo 自检 283 断言全绿实测）。压缩命令（对**已验证的** bundle 直接压，不重新 build，避免踩三重构建的坑）：

```bash
# 从任意已验证的 megasheet.global.js 生成 minify 版
../../node_modules/esbuild/bin/esbuild demos/megasheet.global.js --minify --target=es2019 \
  --banner:js="/* cmx-megasheet 7.5.2 · Apache-2.0 · minified */" \
  --outfile=demos/megasheet.global.js
```

> **上线传输体积**：真正决定用户下载量的是服务器压缩。开 gzip 后此文件传输仅 **97K**、brotli **83K**——务必在 nginx / CDN 开 `gzip` 或 brotli。


## 资源

```
assets/
├── css/site.css       # 设计系统：品牌渐变 · 玻璃拟态 · light/dark CSS 变量主题
└── js/
    ├── i18n.js        # 中英文字典（短串 data-i18n）
    ├── milestones.js  # 26 里程碑单一事实源（design 表格 + demos 画廊共用，双语）
    └── site.js        # 主题 / 语言 / 滚动进入 / 数字滚动 / 移动菜单
```

## 本地预览

```bash
# 任意静态服务器，或直接打开 index.html
python3 -m http.server 8000   # → http://localhost:8000/cmx-mega-sheet/
```

## 设计

- 品牌色：科技蓝 `#4f7cff` → 智能紫 `#7c5cff` → 青 `#23d5c8`
- 双语：短串走 `data-i18n` 字典；长段落用 `data-lang-zh`/`data-lang-en` 成对块，CSS 按 `html[data-lang]` 翻转可见性
- 双主题：所有颜色用 CSS 变量，`html[data-theme]` 切换只翻变量；嵌入的 `<cmx-megasheet>` 主题随站点联动
- 状态记忆：`localStorage` 的 `cmx-ms-theme` / `cmx-ms-lang`，首次跟随系统偏好

© 2026 CMX Platform · Apache-2.0 · 引擎版本 7.5.2
