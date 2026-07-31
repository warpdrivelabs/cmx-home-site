/* cmx-megasheet · 演示页交互动作工具箱
 *
 * 每页 runDemo 完成后自动调 installActions(el)。往顶部工具栏 #m-actions 注入 4 组功能按钮，
 * 点击浮出普通-DOM 面板（非 shadow），面板内控件直接调 <cmx-megasheet> 公共门面，作用于**当前选区**。
 * 四大重点：① 全面格式设置 ② 打印及预览 ③ 浮动对象增删改 ④ 查找排序筛选。
 * 所有操作对真组件生效、多数可撤销（走引擎命令栈），并弹 toast 回执。
 */
;(function () {
  // ── DOM 小工具 ──────────────────────────────────────
  const h = (tag, attrs, kids) => {
    const e = document.createElement(tag)
    if (attrs) for (const k in attrs) {
      if (k === 'class') e.className = attrs[k]
      else if (k === 'html') e.innerHTML = attrs[k]
      else if (k === 'style') e.setAttribute('style', attrs[k])
      else if (k.slice(0, 2) === 'on' && typeof attrs[k] === 'function') e.addEventListener(k.slice(2), attrs[k])
      else if (attrs[k] != null && attrs[k] !== false) e.setAttribute(k, attrs[k] === true ? '' : attrs[k])
    }
    for (const c of [].concat(kids || [])) if (c != null && c !== false) e.appendChild(typeof c === 'string' ? document.createTextNode(c) : c)
    return e
  }
  const $ = (sel, root) => (root || document).querySelector(sel)

  // ── toast 回执 ──────────────────────────────────────
  function toast (msg, kind) {
    let box = $('#act-toast')
    if (!box) { box = h('div', { id: 'act-toast' }); document.body.appendChild(box) }
    const t = h('div', { class: 't ' + (kind || ''), html: msg })
    box.appendChild(t)
    setTimeout(() => { t.style.opacity = '0'; t.style.transition = 'opacity .3s'; setTimeout(() => t.remove(), 300) }, 2400)
  }

  // ── 浮出面板管理（同一时刻仅一个）─────────────────────
  let openPop = null
  function closePop () { if (openPop) { openPop.remove(); openPop = null; document.removeEventListener('mousedown', onDocDown, true) } }
  function onDocDown (e) { if (openPop && !openPop.contains(e.target) && !e.target.closest('.act-btn')) closePop() }
  function popup (btn, title, selTxt, buildBody, wide) {
    if (openPop && openPop.dataset.for === title) { closePop(); return }
    closePop()
    const body = h('div', { class: 'bd' })
    const pop = h('div', { class: 'act-pop' + (wide ? ' wide' : ''), 'data-for': title }, [
      h('div', { class: 'hd' }, [
        h('span', { class: 't' }, title),
        h('span', { class: 'sel', id: 'pop-sel' }, selTxt || ''),
        h('span', { class: 'x', onclick: closePop, title: '关闭' }, '✕'),
      ]),
      body,
    ])
    buildBody(body, pop)
    document.body.appendChild(pop)
    const r = btn.getBoundingClientRect()
    const pw = pop.offsetWidth, ph = pop.offsetHeight
    let left = Math.max(12, Math.min(r.left, window.innerWidth - pw - 12))
    let top = r.bottom + 6
    if (top + ph > window.innerHeight - 10) top = Math.max(10, r.top - ph - 6)
    pop.style.left = left + 'px'; pop.style.top = top + 'px'
    openPop = pop
    setTimeout(() => document.addEventListener('mousedown', onDocDown, true), 0)
    return pop
  }

  // ── 选区读取助手 ────────────────────────────────────
  const sheetOf = (el) => el.getActiveSheetObject()
  function selOf (el) {
    const ws = sheetOf(el)
    const sels = ws && ws.getSelections ? ws.getSelections() : []
    return sels[0] || { row: 0, col: 0, rowCount: 1, colCount: 1 }
  }
  function selText (el) { try { return el.readSelection() } catch (_) { return el.getActiveAddr() } }
  function ensureEditable (el) { if (el.isEditable && !el.isEditable()) el.setEditable(true) }

  // ════════════════════════════════════════════════════
  //  ① 格式设置面板
  // ════════════════════════════════════════════════════
  const FONT_SIZES = [9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36]
  const FONTS = ['default', 'Arial', 'Calibri', '宋体', '微软雅黑', 'Times New Roman', 'Consolas']
  const FILL_SW = ['#ffffff', '#fff2cc', '#fce4d6', '#e2efda', '#dae3f3', '#ededed', '#ffc7ce', '#c6e0b4', '#bdd7ee', '#f8696b', '#ffeb84', '#63be7b']
  const FONT_SW = ['#1c2126', '#c00000', '#0563c1', '#548235', '#7030a0', '#bf8f00', '#ffffff', '#808080']
  const NUM_FORMATS = [
    ['常规', 'General'], ['千分位 1,234.50', '#,##0.00'], ['整数 1,234', '#,##0'],
    ['货币 ¥', '¥#,##0.00'], ['百分比 %', '0.00%'], ['科学 E', '0.00E+00'],
    ['负数红括号', '#,##0.00;[Red](#,##0.00)'], ['日期', 'yyyy-mm-dd'], ['中式日期', 'yyyy年m月d日'],
    ['时间', 'hh:mm:ss'], ['分数', '# ?/?'],
  ]
  const BORDER_KINDS = [['全框', 'all'], ['外框', 'outline'], ['内框', 'inside'], ['上', 'top'], ['下', 'bottom'], ['左', 'left'], ['右', 'right'], ['内横', 'innerHorizontal'], ['内竖', 'innerVertical'], ['清除', 'none']]

  function fmt (el, patch, msg) { ensureEditable(el); el.applySelectionStyle(patch); if (msg) toast(msg) }

  function buildFormat (body, el) {
    const st = (el.getSelectionState && el.getSelectionState().style) || {}
    const chip = (label, patch, msg) => h('button', { class: 'chip', onclick: () => fmt(el, patch, msg) }, label)
    // 字体
    const fontSel = h('select', { class: 'grow' }, FONTS.map(f => h('option', { value: f, selected: (st.fontFamily || 'default') === f }, f)))
    const sizeSel = h('select', {}, FONT_SIZES.map(s => h('option', { value: s, selected: st.fontSize === s }, String(s))))
    body.appendChild(h('div', { class: 'pp-sec' }, [
      h('span', { class: 'lbl' }, '字体 · 字形'),
      h('div', { class: 'pp-row' }, [fontSel, sizeSel, h('button', { class: 'mini', onclick: () => fmt(el, { fontFamily: fontSel.value === 'default' ? undefined : fontSel.value, fontSize: +sizeSel.value }, '字体 ' + fontSel.value + ' · ' + sizeSel.value + 'px') }, '套用')]),
      h('div', { class: 'pp-row' }, [
        h('button', { class: 'chip', onclick: () => fmt(el, { bold: true }, '加粗') }, h('b', {}, 'B 粗')),
        h('button', { class: 'chip', onclick: () => fmt(el, { italic: true }, '斜体') }, h('i', {}, 'I 斜')),
        h('button', { class: 'chip', onclick: () => fmt(el, { underline: true }, '下划线') }, h('span', { style: 'text-decoration:underline' }, 'U 线')),
        chip('清字形', { bold: false, italic: false, underline: false }, '清除字形'),
      ]),
    ]))
    // 颜色
    const foreIn = h('input', { type: 'color', value: (st.foreColor || '#1c2126')[0] === '#' ? st.foreColor : '#1c2126' })
    const backIn = h('input', { type: 'color', value: (st.backColor || '#fff2cc')[0] === '#' ? st.backColor : '#fff2cc' })
    body.appendChild(h('div', { class: 'pp-sec' }, [
      h('span', { class: 'lbl' }, '颜色'),
      h('div', { class: 'pp-row' }, [h('span', { class: 'cap' }, '字色'), foreIn, h('div', { class: 'chip-row' }, FONT_SW.map(c => h('button', { class: 'swatch', style: 'background:' + c, title: c, onclick: () => { foreIn.value = c; fmt(el, { foreColor: c }, '字色 ' + c) } }))), h('button', { class: 'mini', onclick: () => fmt(el, { foreColor: foreIn.value }, '字色 ' + foreIn.value) }, '用')]),
      h('div', { class: 'pp-row' }, [h('span', { class: 'cap' }, '填充'), backIn, h('div', { class: 'chip-row' }, FILL_SW.map(c => h('button', { class: 'swatch', style: 'background:' + c, title: c, onclick: () => { backIn.value = c; fmt(el, { backColor: c }, '填充 ' + c) } }))), h('button', { class: 'mini', onclick: () => fmt(el, { backColor: backIn.value }, '填充 ' + backIn.value) }, '用')]),
      h('div', { class: 'pp-row' }, [h('span', { class: 'cap' }, ''), h('button', { class: 'mini', onclick: () => fmt(el, { backColor: undefined }, '清除填充') }, '清除填充'), h('button', { class: 'mini', onclick: () => fmt(el, { foreColor: undefined }, '清除字色') }, '清除字色')]),
    ]))
    // 对齐 + 换行
    body.appendChild(h('div', { class: 'pp-sec' }, [
      h('span', { class: 'lbl' }, '对齐 · 换行'),
      h('div', { class: 'pp-row' }, [h('span', { class: 'cap' }, '水平'), chip('⬅ 左', { hAlign: 'left' }, '左对齐'), chip('⬍ 中', { hAlign: 'center' }, '居中'), chip('➡ 右', { hAlign: 'right' }, '右对齐')]),
      h('div', { class: 'pp-row' }, [h('span', { class: 'cap' }, '垂直'), chip('⬆ 顶', { vAlign: 'top' }, '顶对齐'), chip('▦ 中', { vAlign: 'middle' }, '垂直居中'), chip('⬇ 底', { vAlign: 'bottom' }, '底对齐')]),
      h('div', { class: 'pp-row' }, [h('span', { class: 'cap' }, '换行'), chip('自动换行', { wordWrap: true }, '自动换行开'), chip('不换行', { wordWrap: false }, '自动换行关'), h('button', { class: 'mini', onclick: () => { el.applyAutoRowHeights(); toast('按内容自适应行高') } }, '自适应行高')]),
    ]))
    // 数字格式
    const numSel = h('select', { class: 'grow' }, NUM_FORMATS.map(([n, f]) => h('option', { value: f, selected: st.formatter === f }, n)))
    const numCustom = h('input', { type: 'text', class: 'grow', placeholder: '自定义，如 #,##0.0"元"', value: st.formatter || '' })
    body.appendChild(h('div', { class: 'pp-sec' }, [
      h('span', { class: 'lbl' }, '数字格式 · M7 格式串引擎'),
      h('div', { class: 'pp-row' }, [numSel, h('button', { class: 'mini', onclick: () => fmt(el, { formatter: numSel.value }, '数字格式') }, '套用')]),
      h('div', { class: 'pp-row' }, [numCustom, h('button', { class: 'mini', onclick: () => fmt(el, { formatter: numCustom.value }, '自定义格式') }, '套用')]),
    ]))
    // 边框
    const bColor = h('input', { type: 'color', value: '#5a6470' })
    const bStyle = h('select', {}, ['thin', 'medium', 'thick', 'dashed', 'dotted', 'double'].map(s => h('option', { value: s }, s)))
    const applyBorder = (k, n) => {
      ensureEditable(el)
      el.applySelectionBorder(k, k === 'none' ? undefined : bColor.value, bStyle.value)
      toast('边框：' + n + ' · ' + bStyle.value)
    }
    body.appendChild(h('div', { class: 'pp-sec' }, [
      h('span', { class: 'lbl' }, '边框 · 可撤销'),
      h('div', { class: 'pp-row' }, [h('span', { class: 'cap' }, '线型'), bColor, bStyle]),
      h('div', { class: 'pp-grid' }, BORDER_KINDS.map(([n, k]) => h('button', { class: 'mini', onclick: () => applyBorder(k, n) }, n))),
      h('div', { class: 'pp-hint', html: '线型：细/中/粗 + 虚线 dashed/点线 dotted/双线 double。设在选区四周或内部，<b style="color:#bcd3ff">选区不变</b>。' }),
    ]))
    // M18 样式细项：删除线 / 旋转 / 缩进 / 缩字 / 对角线
    const rotIn = h('input', { type: 'number', class: 'grow', min: '-90', max: '90', step: '15', value: String(st.textRotation || 0), placeholder: '角度 -90..90' })
    const dColor = h('input', { type: 'color', value: '#5a6470' })
    const dStyle = h('select', {}, ['thin', 'medium', 'thick', 'dashed', 'dotted', 'double'].map(s => h('option', { value: s }, s)))
    const setDiag = (which) => { ensureEditable(el); const edge = { style: dStyle.value, color: dColor.value }; el.applySelectionStyle({ borders: which === 'both' ? { diagonalUp: edge, diagonalDown: edge } : which === 'up' ? { diagonalUp: edge } : { diagonalDown: edge } }); toast('对角线：' + which + ' · ' + dStyle.value) }
    body.appendChild(h('div', { class: 'pp-sec' }, [
      h('span', { class: 'lbl' }, '样式细项 · M18'),
      h('div', { class: 'pp-row' }, [
        h('button', { class: 'chip', onclick: () => fmt(el, { strikethrough: true }, '删除线开') }, h('span', { style: 'text-decoration:line-through' }, 'S 删除线')),
        chip('清删除线', { strikethrough: false }, '删除线关'),
        h('button', { class: 'chip', onclick: () => fmt(el, { shrinkToFit: true }, '缩小填充开') }, '⇲ 缩字适应'),
        chip('清缩字', { shrinkToFit: false }, '缩字关'),
      ]),
      h('div', { class: 'pp-row' }, [h('span', { class: 'cap' }, '旋转'), rotIn, h('button', { class: 'mini', onclick: () => fmt(el, { textRotation: +rotIn.value }, '旋转 ' + rotIn.value + '°') }, '套用'),
        h('button', { class: 'mini', onclick: () => fmt(el, { textRotation: 45 }, '旋转 45°') }, '45°'),
        h('button', { class: 'mini', onclick: () => fmt(el, { textRotation: 90 }, '竖排 90°') }, '90°'),
        h('button', { class: 'mini', onclick: () => fmt(el, { textRotation: 0 }, '取消旋转') }, '0°')]),
      h('div', { class: 'pp-row' }, [h('span', { class: 'cap' }, '缩进'),
        h('button', { class: 'mini', onclick: () => fmt(el, { indent: 1 }, '缩进 1') }, '缩进+'),
        h('button', { class: 'mini', onclick: () => fmt(el, { indent: 2 }, '缩进 2') }, '缩进++'),
        h('button', { class: 'mini', onclick: () => fmt(el, { indent: 0 }, '取消缩进') }, '无缩进'),
        h('span', { class: 'cap' }, '对齐扩'),
        chip('填充', { hAlign: 'fill' }, 'fill 重复填满'),
        chip('两端', { hAlign: 'justify' }, 'justify')]),
      h('div', { class: 'pp-row' }, [h('span', { class: 'cap' }, '对角'), dColor, dStyle,
        h('button', { class: 'mini', onclick: () => setDiag('down') }, '↘ 下'),
        h('button', { class: 'mini', onclick: () => setDiag('up') }, '↗ 上'),
        h('button', { class: 'mini', onclick: () => setDiag('both') }, '✕ 双')]),
    ]))
    // M18 结构化填充：图案 / 渐变
    const pfg = h('input', { type: 'color', value: '#3b6cff' })
    const pbg = h('input', { type: 'color', value: '#ffffff' })
    const patSel = h('select', { class: 'grow' }, [['纯色', 'solid'], ['网格', 'grid'], ['斜线↘', 'down'], ['斜线↗', 'up'], ['横线', 'horizontal'], ['竖线', 'vertical'], ['交叉', 'trellis'], ['浅网格', 'lightGrid'], ['灰50%', 'gray50'], ['灰25%', 'gray25']].map(([n, v]) => h('option', { value: v }, n)))
    const g1 = h('input', { type: 'color', value: '#ffffff' })
    const g2 = h('input', { type: 'color', value: '#3b6cff' })
    const gDeg = h('input', { type: 'number', min: '0', max: '360', step: '45', value: '0', style: 'width:56px' })
    body.appendChild(h('div', { class: 'pp-sec' }, [
      h('span', { class: 'lbl' }, '填充（图案 / 渐变）· M18'),
      h('div', { class: 'pp-row' }, [h('span', { class: 'cap' }, '图案'), patSel, h('span', { class: 'cap' }, '前'), pfg, h('span', { class: 'cap' }, '底'), pbg,
        h('button', { class: 'mini', onclick: () => { ensureEditable(el); el.applySelectionFill({ type: 'pattern', pattern: patSel.value, fgColor: pfg.value, bgColor: pbg.value }); toast('图案填充 ' + patSel.value) } }, '套用')]),
      h('div', { class: 'pp-row' }, [h('span', { class: 'cap' }, '渐变'), g1, '→', g2, h('span', { class: 'cap' }, '角'), gDeg,
        h('button', { class: 'mini', onclick: () => { ensureEditable(el); el.applySelectionFill({ type: 'gradient', kind: 'linear', degree: +gDeg.value, stops: [{ pos: 0, color: g1.value }, { pos: 1, color: g2.value }] }); toast('渐变填充 ' + gDeg.value + '°') } }, '套用')]),
      h('div', { class: 'pp-row' }, [h('span', { class: 'cap' }, ''), h('button', { class: 'mini', onclick: () => { ensureEditable(el); el.applySelectionFill(null); toast('清除填充') } }, '清除填充')]),
      h('div', { class: 'pp-hint', html: '图案填充=前景线族 + 底色；渐变=线性多停止点（手写插值，零依赖）。均可 <code>↶撤销</code>、随 <code>XLSX</code> 往返。' }),
    ]))
    // 结构
    body.appendChild(h('div', { class: 'pp-sec' }, [
      h('span', { class: 'lbl' }, '单元格 · 结构（均可撤销）'),
      h('div', { class: 'pp-grid' }, [
        h('button', { class: 'mini', onclick: () => { el.mergeSelection(); toast('合并') } }, '合并'),
        h('button', { class: 'mini', onclick: () => { el.unmergeSelection(); toast('拆分') } }, '拆分'),
        h('button', { class: 'mini', onclick: () => { el.insertRows(1); toast('插入行') } }, '＋行'),
        h('button', { class: 'mini', onclick: () => { el.deleteRows(1); toast('删除行') } }, '－行'),
        h('button', { class: 'mini', onclick: () => { el.insertColumns(1); toast('插入列') } }, '＋列'),
        h('button', { class: 'mini', onclick: () => { el.deleteColumns(1); toast('删除列') } }, '－列'),
        h('button', { class: 'mini', onclick: () => { el.clearSelection('format'); toast('清除格式') } }, '清格式'),
        h('button', { class: 'mini', onclick: () => { el.copyFormat(); toast('拷格式：选目标后点“刷”') } }, '拷格式'),
        h('button', { class: 'mini', onclick: () => { el.pasteFormat(); toast('格式刷已施用') } }, '刷格式'),
        h('button', { class: 'mini', onclick: () => { el.undo(); toast('撤销') } }, '↶ 撤销'),
        h('button', { class: 'mini', onclick: () => { el.redo(); toast('重做') } }, '↷ 重做'),
      ]),
      h('div', { class: 'pp-hint', html: '作用于<b style="color:#bcd3ff">当前选区</b>——先在左侧表格拖选再操作。数字格式走 <code>M7</code> 引擎；边框/合并/增删可 <code>↶撤销</code>。' }),
    ]))
  }

  // ════════════════════════════════════════════════════
  //  ② 打印及预览面板
  // ════════════════════════════════════════════════════
  function openPreview (title, sub, srcdoc, isPdf) {
    const iframe = h('iframe', {})
    const win = h('div', { class: 'win' }, [
      h('div', { class: 'hd' }, [
        h('span', { class: 't' }, title), h('span', { class: 'sub' }, sub),
        h('div', { class: 'sp' }, [
          isPdf ? null : h('button', { class: 'mini', onclick: () => { const w = iframe.contentWindow; w && w.print && w.print() } }, '🖨 打印此预览'),
          h('button', { class: 'mini', onclick: () => modal.remove() }, '✕ 关闭'),
        ]),
      ]),
      h('div', { class: 'frame' }, [iframe]),
    ])
    const modal = h('div', { class: 'act-modal', onclick: (e) => { if (e.target === modal) modal.remove() } }, [win])
    document.body.appendChild(modal)
    if (isPdf) iframe.src = srcdoc
    else iframe.srcdoc = srcdoc
  }

  function buildPrint (body, el) {
    const ps = (el.getPageSetup && el.getPageSetup()) || {}
    const orient = h('select', {}, [['portrait', '纵向'], ['landscape', '横向']].map(([v, n]) => h('option', { value: v, selected: (ps.orientation || 'portrait') === v }, n)))
    const paper = h('select', {}, ['A4', 'A3', 'Letter', 'Legal'].map(p => h('option', { value: p, selected: (ps.paperSize || 'A4') === p }, p)))
    const scale = h('input', { type: 'number', value: ps.scale || 100, min: 10, max: 400, step: 5 })
    const fitW = h('input', { type: 'number', value: (ps.fitToPages && ps.fitToPages.width) || 0, min: 0, max: 20, style: 'width:56px' })
    const fitH = h('input', { type: 'number', value: (ps.fitToPages && ps.fitToPages.height) || 0, min: 0, max: 20, style: 'width:56px' })
    const titleRow = h('input', { type: 'text', value: (ps.printTitles && ps.printTitles.rowEnd != null) ? (ps.printTitles.rowStart + 1) + ':' + (ps.printTitles.rowEnd + 1) : '', placeholder: '如 1:1', style: 'width:70px' })
    const header = h('input', { type: 'text', class: 'grow', value: ps.header || '', placeholder: '页眉 支持 &P 页码 &N 总页' })
    const footer = h('input', { type: 'text', class: 'grow', value: ps.footer || '', placeholder: '页脚' })
    const grid = h('input', { type: 'checkbox' }); if (ps.showGridlines) grid.checked = true
    const usePrintArea = h('input', { type: 'checkbox' }); if (ps.printArea) usePrintArea.checked = true
    const pageInfo = h('span', { class: 'sel', style: 'color:var(--cyan)' }, '')

    function collectSetup () {
      const setup = { orientation: orient.value, paperSize: paper.value }
      if (+fitW.value > 0 || +fitH.value > 0) setup.fitToPages = { width: +fitW.value, height: +fitH.value }
      else setup.scale = +scale.value
      const tr = titleRow.value.trim().match(/^(\d+):(\d+)$/)
      if (tr) setup.printTitles = { rowStart: +tr[1] - 1, rowEnd: +tr[2] - 1 }
      if (header.value) setup.header = header.value
      if (footer.value) setup.footer = footer.value
      setup.showGridlines = grid.checked
      return setup
    }
    function applySetup () {
      el.setPageSetup(collectSetup())
      if (usePrintArea.checked) el.setPrintArea(selOf(el)); else el.setPrintArea(null)
      const pc = el.getPageCount()
      pageInfo.textContent = pc.total + ' 页（' + pc.pagesWide + '×' + pc.pagesTall + '）'
      toast('页面设置已应用 · 共 ' + pc.total + ' 页')
      return pc
    }

    body.appendChild(h('div', { class: 'pp-sec' }, [
      h('span', { class: 'lbl' }, '页面设置'),
      h('div', { class: 'pp-row' }, [h('span', { class: 'cap' }, '方向'), orient, h('span', { class: 'cap' }, '纸张'), paper]),
      h('div', { class: 'pp-row' }, [h('span', { class: 'cap' }, '缩放%'), scale, h('span', { class: 'cap' }, '适合页'), fitW, h('span', {}, '宽 ×'), fitH, h('span', {}, '高')]),
      h('div', { class: 'pp-row' }, [h('span', { class: 'cap' }, '重复行'), titleRow, h('label', { class: 'ck' }, [grid, '打印网格线'])]),
      h('div', { class: 'pp-row' }, [h('span', { class: 'cap' }, '页眉'), header]),
      h('div', { class: 'pp-row' }, [h('span', { class: 'cap' }, '页脚'), footer]),
      h('div', { class: 'pp-row' }, [h('label', { class: 'ck' }, [usePrintArea, '打印区域 = 当前选区']), h('button', { class: 'mini', onclick: applySetup }, '应用设置'), pageInfo]),
    ]))
    body.appendChild(h('div', { class: 'pp-sec' }, [
      h('span', { class: 'lbl' }, '预览 · 导出 · 打印'),
      h('div', { class: 'pp-grid' }, [
        h('button', { class: 'mini', onclick: () => { applySetup(); openPreview('HTML 打印预览', selText(el), el.exportHtml({ fullDocument: true }), false) } }, '🔍 HTML 预览'),
        h('button', { class: 'mini', onclick: () => { applySetup(); const bytes = el.exportPdf(); const blob = new Blob([bytes], { type: 'application/pdf' }); openPreview('PDF 预览（手写零依赖 PDF）', bytes.length + ' 字节 · %PDF', URL.createObjectURL(blob), true); toast('PDF 已生成 ' + bytes.length + ' 字节') } }, '📄 PDF 预览'),
        h('button', { class: 'mini', onclick: () => { applySetup(); el.print(); toast('已调起浏览器打印') } }, '🖨 直接打印'),
        h('button', { class: 'mini', onclick: () => { applySetup(); download(el.exportPdf(), 'cmx-megasheet.pdf', 'application/pdf'); toast('PDF 已下载') } }, '⬇ 下载 PDF'),
        h('button', { class: 'mini', onclick: () => { applySetup(); download(new TextEncoder().encode(el.exportHtml({ fullDocument: true })), 'cmx-megasheet.html', 'text/html'); toast('HTML 已下载') } }, '⬇ 下载 HTML'),
        h('button', { class: 'mini', onclick: () => { const pc = el.getPageCount(); toast('当前分页：' + pc.total + ' 页（' + pc.pagesWide + '×' + pc.pagesTall + '）') } }, '# 页数'),
      ]),
      h('div', { class: 'pp-hint', html: 'PDF 为<b style="color:#bcd3ff">零依赖手写</b>（同 ZIP/DEFLATE），预览在浏览器内置查看器渲染；HTML 导出带条件格式底色 + 合并。' }),
    ]))
  }

  function download (bytes, name, mime) {
    const blob = new Blob([bytes], { type: mime })
    const url = URL.createObjectURL(blob)
    const a = h('a', { href: url, download: name }); document.body.appendChild(a); a.click()
    setTimeout(() => { URL.revokeObjectURL(url); a.remove() }, 1500)
  }

  // ════════════════════════════════════════════════════
  //  ③ 浮动对象增删改面板
  // ════════════════════════════════════════════════════
  function anchorFromSel (el) {
    const s = selOf(el)
    // 若单格选区，给个合理默认尺寸（5 行 × 4 列）
    const rows = s.rowCount > 1 ? s.rowCount : 6
    const cols = s.colCount > 1 ? s.colCount : 5
    return { fromRow: s.row, fromCol: s.col, toRow: s.row + rows, toCol: s.col + cols }
  }
  function refreshObjList (listBox, el) {
    listBox.innerHTML = ''
    const objs = el.listFloatingObjects()
    if (!objs.length) { listBox.appendChild(h('div', { class: 'obj-empty' }, '（暂无浮动对象）')); return }
    for (const o of objs) {
      const a = o.anchor
      const desc = (o.kind === 'chart' ? ('图表·' + (o.chart && o.chart.chartType || '')) : o.kind === 'shape' ? ('形状·' + (o.shape && o.shape.type || '')) : '图片') +
        '  @R' + (a.fromRow + 1) + 'C' + (a.fromCol + 1)
      listBox.appendChild(h('div', { class: 'obj-item' }, [
        h('span', { class: 'k' }, o.kind === 'chart' ? '📊' : o.kind === 'shape' ? '⬭' : '🖼'),
        h('span', { class: 'a' }, desc),
        h('span', { class: 'del', title: '删除', onclick: () => { el.removeFloatingObject(o.id); refreshObjList(listBox, el); toast('已删除 ' + o.id) } }, '删除'),
      ]))
    }
  }

  function buildFloating (body, el) {
    const chartType = h('select', {}, [['column', '柱状图'], ['bar', '条形图'], ['line', '折线图'], ['area', '面积图'], ['pie', '饼图']].map(([v, n]) => h('option', { value: v }, n)))
    const chartTitle = h('input', { type: 'text', class: 'grow', value: '季度销量', placeholder: '图表标题' })
    const rowHdr = h('input', { type: 'checkbox' }); rowHdr.checked = true
    const colHdr = h('input', { type: 'checkbox' }); colHdr.checked = true
    body.appendChild(h('div', { class: 'pp-sec' }, [
      h('span', { class: 'lbl' }, '插入图表（数据源 = 当前选区，手写零依赖）'),
      h('div', { class: 'pp-row' }, [chartType, chartTitle]),
      h('div', { class: 'pp-row' }, [h('label', { class: 'ck' }, [rowHdr, '首行表头']), h('label', { class: 'ck' }, [colHdr, '首列标签'])]),
      h('div', { class: 'pp-row' }, [h('button', { class: 'mini', onclick: () => {
        const src = selOf(el)
        if (src.rowCount < 2 || src.colCount < 1) { toast('请先在表格拖选一块数据源区域（≥2行）', 'bad'); return }
        // 图表锚点放在数据源右侧，避免遮挡
        const anchor = { fromRow: src.row, fromCol: src.col + src.colCount + 1, toRow: src.row + Math.max(9, src.rowCount), toCol: src.col + src.colCount + 7 }
        const id = el.insertChart(anchor, { chartType: chartType.value, dataRange: { row: src.row, col: src.col, rowCount: src.rowCount, colCount: src.colCount }, title: chartTitle.value, firstRowHeader: rowHdr.checked, firstColHeader: colHdr.checked })
        refreshObjList(listBox, el); toast('已插入' + chartType.options[chartType.selectedIndex].text + ' ' + id)
      } }, '＋ 插入图表（锚数据右侧）')]),
    ]))
    // 形状
    const shapeType = h('select', {}, [['rect', '矩形'], ['ellipse', '椭圆'], ['line', '直线']].map(([v, n]) => h('option', { value: v }, n)))
    const shapeFill = h('input', { type: 'color', value: '#5a8ce6' })
    const shapeStroke = h('input', { type: 'color', value: '#2b4c7e' })
    body.appendChild(h('div', { class: 'pp-sec' }, [
      h('span', { class: 'lbl' }, '插入形状（锚当前选区）'),
      h('div', { class: 'pp-row' }, [shapeType, h('span', { class: 'cap' }, '填充'), shapeFill, h('span', { class: 'cap' }, '描边'), shapeStroke]),
      h('div', { class: 'pp-row' }, [h('button', { class: 'mini', onclick: () => {
        const id = el.insertShape(anchorFromSel(el), { type: shapeType.value, fill: shapeFill.value + '66', stroke: shapeStroke.value })
        refreshObjList(listBox, el); toast('已插入形状 ' + id)
      } }, '＋ 插入形状')]),
    ]))
    // 图片 + 批注
    const imgUrl = h('input', { type: 'text', class: 'grow', placeholder: '图片 URL 或 data:base64' })
    const cmtText = h('input', { type: 'text', class: 'grow', placeholder: '批注内容' })
    body.appendChild(h('div', { class: 'pp-sec' }, [
      h('span', { class: 'lbl' }, '图片 · 批注'),
      h('div', { class: 'pp-row' }, [imgUrl, h('button', { class: 'mini', onclick: () => { if (!imgUrl.value) { toast('请填图片 URL', 'bad'); return } const id = el.insertImage(anchorFromSel(el), imgUrl.value); refreshObjList(listBox, el); toast('已插入图片 ' + id) } }, '＋ 图片')]),
      h('div', { class: 'pp-row' }, [cmtText, h('button', { class: 'mini', onclick: () => { const s = selOf(el); el.addComment(s.row, s.col, { text: cmtText.value || '（批注）', author: '演示' }); toast('已在 ' + el.getActiveAddr() + ' 加批注') } }, '＋ 批注')]),
    ]))
    // 列表 + 删除
    const listBox = h('div', { class: 'obj-list' })
    body.appendChild(h('div', { class: 'pp-sec' }, [
      h('span', { class: 'lbl' }, '当前浮动对象（点删除移除）'),
      listBox,
      h('div', { class: 'pp-actions' }, [
        h('button', { class: 'mini', onclick: () => { const objs = el.listFloatingObjects().slice(); objs.forEach(o => el.removeFloatingObject(o.id)); refreshObjList(listBox, el); toast('已清空浮动对象') } }, '清空全部'),
      ]),
      h('div', { class: 'pp-hint', html: '对象经 <code>getCellRect</code> 双格锚定——滚动/缩放/冻结<b style="color:#bcd3ff">自动跟随</b>。图表随数据源格值实时取数。' }),
    ]))
    refreshObjList(listBox, el)
  }

  // ════════════════════════════════════════════════════
  //  ④ 查找 · 排序 · 筛选面板
  // ════════════════════════════════════════════════════
  function colLetter (i) { let s = ''; i++; while (i > 0) { const m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = (i - m - 1) / 26 } return s }

  function buildData (body, el) {
    // — 查找替换 —
    const findIn = h('input', { type: 'text', class: 'grow', placeholder: '查找内容' })
    const replIn = h('input', { type: 'text', class: 'grow', placeholder: '替换为' })
    const mcase = h('input', { type: 'checkbox' })
    const mwhole = h('input', { type: 'checkbox' })
    const mregex = h('input', { type: 'checkbox' })
    const findCount = h('span', { class: 'sel', style: 'color:var(--cyan)' }, '')
    let cursor = 0
    const opts = () => ({ matchCase: mcase.checked, wholeCell: mwhole.checked, useRegex: mregex.checked })
    body.appendChild(h('div', { class: 'pp-sec' }, [
      h('span', { class: 'lbl' }, '查找 · 替换'),
      h('div', { class: 'pp-row' }, [findIn]),
      h('div', { class: 'pp-row' }, [replIn]),
      h('div', { class: 'pp-row' }, [h('label', { class: 'ck' }, [mcase, '区分大小写']), h('label', { class: 'ck' }, [mwhole, '整格']), h('label', { class: 'ck' }, [mregex, '正则'])]),
      h('div', { class: 'pp-row' }, [
        h('button', { class: 'mini', onclick: () => { const n = el.find(findIn.value, opts()).length; findCount.textContent = n + ' 处'; toast('找到 ' + n + ' 处'); if (n) { cursor = 0; el.findAndSelect(findIn.value, 0, opts()) } } }, '查找全部'),
        h('button', { class: 'mini', onclick: () => { const n = el.find(findIn.value, opts()).length; if (!n) { toast('无匹配', 'bad'); return } cursor = (cursor + 1) % n; el.findAndSelect(findIn.value, cursor, opts()); findCount.textContent = (cursor + 1) + '/' + n } }, '下一个 ▶'),
        h('button', { class: 'mini', onclick: () => { const c = el.replaceAll(findIn.value, replIn.value, opts()); toast('替换 ' + c + ' 处', c ? 'ok' : 'bad'); findCount.textContent = '替换 ' + c }, style: 'border-color:var(--accent)' }, '全部替换'),
        findCount,
      ]),
    ]))
    // — 排序 —
    const sortCol1 = h('input', { type: 'text', value: colLetter(selOf(el).col), placeholder: '列', style: 'width:48px' })
    const sortDir1 = h('select', {}, [['asc', '升序'], ['desc', '降序']].map(([v, n]) => h('option', { value: v }, n)))
    const sortCol2 = h('input', { type: 'text', placeholder: '次列(可空)', style: 'width:64px' })
    const sortDir2 = h('select', {}, [['asc', '升序'], ['desc', '降序']].map(([v, n]) => h('option', { value: v }, n)))
    const hasHdr = h('input', { type: 'checkbox' }); hasHdr.checked = true
    body.appendChild(h('div', { class: 'pp-sec' }, [
      h('span', { class: 'lbl' }, '排序（作用于当前选区 · 可撤销）'),
      h('div', { class: 'pp-row' }, [h('span', { class: 'cap' }, '主'), sortCol1, sortDir1, h('span', { class: 'cap' }, '次'), sortCol2, sortDir2]),
      h('div', { class: 'pp-row' }, [h('label', { class: 'ck' }, [hasHdr, '首行为表头（不参与排序）']), h('button', { class: 'mini', onclick: () => {
        const range = selOf(el)
        if (range.rowCount < 2) { toast('请先拖选要排序的数据区域', 'bad'); return }
        const keys = []
        const c1 = letterToCol(sortCol1.value); if (c1 != null) keys.push({ col: c1, ascending: sortDir1.value === 'asc' })
        const c2 = letterToCol(sortCol2.value); if (c2 != null) keys.push({ col: c2, ascending: sortDir2.value === 'asc' })
        if (!keys.length) { toast('请填排序列（如 B）', 'bad'); return }
        el.sortRange(range, keys, hasHdr.checked); toast('已按 ' + keys.map(k => colLetter(k.col) + (k.ascending ? '↑' : '↓')).join(', ') + ' 排序')
      } }, '执行排序')]),
    ]))
    // — 自动筛选 —
    const filCol = h('input', { type: 'text', value: colLetter(selOf(el).col), placeholder: '列', style: 'width:48px' })
    const filOp = h('select', {}, [['gt', '>'], ['ge', '≥'], ['lt', '<'], ['le', '≤'], ['eq', '='], ['ne', '≠'], ['contains', '包含'], ['startsWith', '开头是'], ['topN', 'Top N']].map(([v, n]) => h('option', { value: v }, n)))
    const filVal = h('input', { type: 'text', placeholder: '值', style: 'width:80px' })
    body.appendChild(h('div', { class: 'pp-sec' }, [
      h('span', { class: 'lbl' }, '自动筛选'),
      h('div', { class: 'pp-row' }, [h('button', { class: 'mini', onclick: () => { const r = selOf(el); if (r.rowCount < 2) { toast('请先拖选含表头的数据区', 'bad'); return } el.setAutoFilter(r); toast('已开启筛选（列头现 ▼）') } }, '开启筛选=选区'), h('button', { class: 'mini', onclick: () => { el.setAutoFilter(null); toast('已关闭筛选') } }, '关闭')]),
      h('div', { class: 'pp-row' }, [h('span', { class: 'cap' }, '条件'), filCol, filOp, filVal]),
      h('div', { class: 'pp-row' }, [
        h('button', { class: 'mini', onclick: () => {
          const c = letterToCol(filCol.value); if (c == null) { toast('请填筛选列', 'bad'); return }
          const raw = filVal.value.trim()
          const num = Number(raw)
          const val = raw !== '' && !Number.isNaN(num) ? num : raw
          el.applyFilter(c, { condition: { op: filOp.value, value: val } })
          toast('筛选 ' + colLetter(c) + ' ' + filOp.options[filOp.selectedIndex].text + ' ' + raw)
        }, style: 'border-color:var(--accent)' }, '应用条件'),
        h('button', { class: 'mini', onclick: () => { el.clearFilter(); toast('已清除筛选条件（全部恢复可见）') } }, '清除条件'),
      ]),
      h('div', { class: 'pp-hint', html: '筛选/排序作用于<b style="color:#bcd3ff">当前选区</b>（须含表头行）；<code>Top N</code> 时“值”填 N。列头 ▼ 亦可直接点开面板。' }),
    ]))
  }
  function letterToCol (s) { s = (s || '').trim().toUpperCase(); if (!/^[A-Z]+$/.test(s)) return null; let n = 0; for (const ch of s) n = n * 26 + (ch.charCodeAt(0) - 64); return n - 1 }

  // ════════════════════════════════════════════════════
  //  选择性粘贴面板（M18）
  // ════════════════════════════════════════════════════
  function buildPaste (body, el) {
    const contentSel = h('select', { class: 'grow' }, [['全部', 'all'], ['仅值', 'values'], ['值+公式', 'formulas'], ['仅格式', 'formats']].map(([n, v]) => h('option', { value: v }, n)))
    const opSel = h('select', {}, [['无', 'none'], ['加', 'add'], ['减', 'subtract'], ['乘', 'multiply'], ['除', 'divide']].map(([n, v]) => h('option', { value: v }, n)))
    const transpose = h('input', { type: 'checkbox' })
    const skipBlanks = h('input', { type: 'checkbox' })
    const doPaste = () => {
      ensureEditable(el)
      const ok = el.pasteSpecial({ content: contentSel.value, operation: opSel.value, transpose: transpose.checked, skipBlanks: skipBlanks.checked })
      toast(ok ? '选择性粘贴：' + contentSel.value + (opSel.value !== 'none' ? ' · ' + opSel.value : '') + (transpose.checked ? ' · 转置' : '') : '剪贴板为空，请先复制', ok ? 'ok' : 'bad')
    }
    body.appendChild(h('div', { class: 'pp-sec' }, [
      h('span', { class: 'lbl' }, '① 先复制源区'),
      h('div', { class: 'pp-row' }, [h('button', { class: 'mini', onclick: () => { el.copySelection(); toast('已复制当前选区（也可 Ctrl+C）') } }, '复制选区'),
        h('span', { class: 'pp-hint', html: '在表格里拖选源区，点此或 <code>Ctrl+C</code> 复制，再选目标格粘贴。' })]),
    ]))
    body.appendChild(h('div', { class: 'pp-sec' }, [
      h('span', { class: 'lbl' }, '② 选择性粘贴选项 · M18'),
      h('div', { class: 'pp-row' }, [h('span', { class: 'cap' }, '内容'), contentSel, h('span', { class: 'cap' }, '运算'), opSel]),
      h('div', { class: 'pp-row' }, [h('label', { class: 'ck' }, [transpose, '转置（行列互换）']), h('label', { class: 'ck' }, [skipBlanks, '跳过空格'])]),
      h('div', { class: 'pp-row' }, [h('button', { class: 'mini', style: 'border-color:var(--accent)', onclick: doPaste }, '粘贴到当前格')]),
      h('div', { class: 'pp-hint', html: '内容=值/公式/格式取舍；运算=与目标现值加减乘除；转置=行列互换；均可 <code>↶撤销</code>。' }),
    ]))
    body.appendChild(h('div', { class: 'pp-sec' }, [
      h('span', { class: 'lbl' }, '快捷预设'),
      h('div', { class: 'pp-grid' }, [
        h('button', { class: 'mini', onclick: () => { ensureEditable(el); el.pasteSpecial({ content: 'values' }); toast('粘贴为值') } }, '仅值'),
        h('button', { class: 'mini', onclick: () => { ensureEditable(el); el.pasteSpecial({ content: 'formats' }); toast('粘贴格式') } }, '仅格式'),
        h('button', { class: 'mini', onclick: () => { ensureEditable(el); el.pasteSpecial({ transpose: true }); toast('转置粘贴') } }, '转置'),
        h('button', { class: 'mini', onclick: () => { ensureEditable(el); el.pasteSpecial({ content: 'values', operation: 'add' }); toast('累加粘贴') } }, '累加'),
      ]),
    ]))
  }

  // ════════════════════════════════════════════════════
  //  安装：往工具栏注入 4 组按钮
  // ════════════════════════════════════════════════════
  function installActions (el) {
    const host = $('#m-actions')
    if (!host || host.dataset.wired) return
    host.dataset.wired = '1'
    const mk = (icon, label, title, builder, wide) => {
      const btn = h('button', { class: 'act-btn', title }, [h('span', { class: 'ic' }, icon), label])
      btn.addEventListener('click', () => popup(btn, title, selText(el), (body) => builder(body, el), wide))
      return btn
    }
    // 选区回显随事件更新
    el.addEventListener('cmx-cell-selected', () => { const s = $('#pop-sel'); if (s) s.textContent = selText(el) })
    host.appendChild(h('div', { class: 'act-group' }, [
      mk('🎨', '格式设置', '① 全面格式设置：字体/颜色/对齐/数字格式/边框/合并', buildFormat),
      mk('🖨', '打印预览', '② 打印及预览：页面设置 + HTML/PDF 预览 + 打印', buildPrint),
    ]))
    host.appendChild(h('div', { class: 'act-group' }, [
      mk('📊', '浮动对象', '③ 浮动对象增删改：图表/形状/图片/批注', buildFloating),
      mk('🔎', '查找筛选', '④ 查找/排序/筛选：设置与应用', buildData, true),
      mk('📋', '选择性粘贴', 'M18 选择性粘贴：值/公式/格式/转置/运算/跳空', buildPaste),
    ]))
  }

  window.installActions = installActions
})()
