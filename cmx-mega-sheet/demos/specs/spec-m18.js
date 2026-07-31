/* M18 · 样式细项 + 填充模型 + Paste Special —— 断言同源 verify-m18.mjs */
window.__SPEC__ = {
  id: 'M18',
  title: '样式细项 + 填充模型 + Paste Special',
  sub: 'V3 第二步 · 补 Excel「15 必备」第 5、9 项半档：删除线/旋转/缩进/shrink/对角边框、图案+渐变填充、选择性粘贴（值/公式/格式/转置/运算/跳空）',
  tags: ['style', 'fill', 'paste-special'],
  features: [
    '<b>样式细项</b>：strikethrough（删除线）、textRotation（−90..90 竖排）、indent（缩进）、shrinkToFit（超宽缩字）——经通用 <code>applySelectionStyle</code> 零门面改动流通',
    '<b>对角边框</b>：Borders 加 diagonalUp/Down，drawCellBorders 描线 + XLSX <code>&lt;diagonal&gt;</code> 往返',
    '<b>结构化填充 CellFill</b>：solid/pattern（18 种 patternType 线族）/gradient（线性多停止点，手写插值分带，零 canvas 渐变 API 依赖）',
    '<b>hAlign 全变体</b>：fill（重复填满）/justify/centerContinuous',
    '<b>Paste Special</b> <code>pasteSpecial(opts)</code>：content（值/公式/格式）× operation（加减乘除）× transpose × skipBlanks，复用 Clipboard capture/snapshot',
    '<b>画=点不变式延续</b>：旋转仅在 drawCellText 内 transform，getCellRect/hitTest 零改（命中仍按矩形格，对齐 Excel）',
    '<b>零依赖持久化</b>：新样式键随中性 snapshot + XLSX 往返（strike/rotation/indent/对角/图案/渐变近似）',
  ],
  setup (M, el, log) {
    el.loadWorkbook((wb) => {
      wb.clearSheets()
      const s = new M.Worksheet('M18 · 样式', { rowCount: 40, colCount: 15, styleSheet: wb.styleSheet })
      s.getCell(0, 0).value('旋转45°'); s.getCell(0, 1).value('删除线'); s.getCell(0, 2).value('缩进')
      s.getCell(2, 2).value('对角')
      s.getCell(3, 0).value('图案'); s.getCell(3, 1).value('渐变')
      // Paste Special 源区 A10:B11（数值 + 公式）
      s.getCell(9, 0).value(10); s.getCell(9, 1).value(20)
      s.getCell(10, 0).value(3).formula('=1+2'); s.getCell(10, 1).value(100)
      wb.appendSheet(s)
    })
    const ws = el.getActiveSheetObject()
    // 样式细项（通用门面）
    el.setSelection(0, 0, 1, 1); el.applySelectionStyle({ textRotation: 45 })
    el.setSelection(0, 1, 1, 1); el.applySelectionStyle({ strikethrough: true })
    el.setSelection(0, 2, 1, 1); el.applySelectionStyle({ indent: 3, shrinkToFit: true })
    // 对角边框
    ws.setStyle(2, 2, { borders: { diagonalDown: { style: 'thick', color: '#ff0000' } } })
    // 填充：图案 + 渐变
    el.setSelection(3, 0, 1, 1); el.applySelectionFill({ type: 'pattern', pattern: 'grid', fgColor: '#3b6cff', bgColor: '#eef2ff' })
    el.setSelection(3, 1, 1, 1); el.applySelectionFill({ type: 'gradient', kind: 'linear', degree: 90, stops: [{ pos: 0, color: '#ffffff' }, { pos: 1, color: '#3b6cff' }] })
    // hAlign 新变体
    el.setSelection(4, 0, 1, 1); el.applySelectionStyle({ hAlign: 'fill' })
    el.setSelection(0, 0, 1, 1)
    log('样式细项 + 对角 + 图案/渐变填充 + hAlign fill 已施用')
  },
  async checks (M, el, log) {
    const ws = el.getActiveSheetObject()
    // 样式细项落格
    const rot = ws.getStyle(0, 0)?.textRotation
    const strike = ws.getStyle(0, 1)?.strikethrough
    const indent = ws.getStyle(0, 2)?.indent
    const shrink = ws.getStyle(0, 2)?.shrinkToFit
    const diag = ws.getStyle(2, 2)?.borders?.diagonalDown?.style
    const patType = ws.getStyle(3, 0)?.fill?.type
    const gradType = ws.getStyle(3, 1)?.fill?.type
    const hFill = ws.getStyle(4, 0)?.hAlign

    // Paste Special：复制 A10:B11 → values / transpose / add
    el.setSelection(9, 0, 2, 2); el.copySelection()
    el.setSelection(20, 0, 1, 1); const okV = el.pasteSpecial({ content: 'values' })
    const psValue = ws.getValue(21, 0)          // A11 公式=3 → 纯值 3
    const psNoFormula = !ws.getCellData(21, 0)?.formula

    el.setSelection(9, 0, 2, 2); el.copySelection()
    el.setSelection(25, 0, 1, 1); el.pasteSpecial({ transpose: true })
    const psTa = ws.getValue(25, 0)             // (9,0)=10
    const psTb = ws.getValue(25, 1)             // 转置后 (10,0)=3 → (25,1)

    ws.setValue(30, 0, 500)
    el.setSelection(9, 0, 1, 1); el.copySelection()
    el.setSelection(30, 0, 1, 1); el.pasteSpecial({ content: 'values', operation: 'add' })
    const psAdd = ws.getValue(30, 0)            // 500 + 10 = 510

    // 快照往返：新键保留
    const snap = el.getWorkbookJson()
    await el.setWorkbookJson(snap)
    await new Promise(r => setTimeout(r, 40))
    const ws2 = el.getActiveSheetObject()
    const rtRot = ws2.getStyle(0, 0)?.textRotation
    const rtDiag = ws2.getStyle(2, 2)?.borders?.diagonalDown?.style
    const rtGrad = ws2.getStyle(3, 1)?.fill?.type
    log('Paste Special：values→' + psValue + ' · transpose · add→' + psAdd + ' · 快照往返保键')
    el.setSelection(0, 0, 1, 1)

    return [
      ['textRotation = 45', rot === 45, rot],
      ['strikethrough', strike === true, String(strike)],
      ['indent = 3', indent === 3, indent],
      ['shrinkToFit', shrink === true, String(shrink)],
      ['对角边框 diagonalDown = thick', diag === 'thick', diag],
      ['图案填充 type = pattern', patType === 'pattern', patType],
      ['渐变填充 type = gradient', gradType === 'gradient', gradType],
      ['hAlign = fill', hFill === 'fill', hFill],
      ['PasteSpecial values 落格', okV === true, String(okV)],
      ['粘贴为值 A11 = 3', psValue === 3, psValue],
      ['粘贴为值去公式', psNoFormula === true, String(psNoFormula)],
      ['转置 A=10', psTa === 10, psTa],
      ['转置 B=3（行→列）', psTb === 3, psTb],
      ['运算 add 500+10 = 510', psAdd === 510, psAdd],
      ['快照往返 · 旋转保留', rtRot === 45, rtRot],
      ['快照往返 · 对角保留', rtDiag === 'thick', rtDiag],
      ['快照往返 · 渐变保留', rtGrad === 'gradient', rtGrad],
    ]
  },
}
