/* M9 · 冻结窗格 · 动几何四象限 —— 断言同源 verify-m9.mjs */
window.__SPEC__ = {
  id: 'M9',
  title: '冻结窗格 · 动几何四象限',
  sub: 'Viewport 从单滚动段变四象限 · 冻结带钉住 · getCellRect↔hitTest 跨象限往返 · 向后兼容零风险',
  tags: ['PaneLayout', 'SheetGeometry', 'four-quadrant'],
  features: [
    '<b>最难的地基改造</b>：Viewport 从单滚动段 → BR/TR/BL/TL 四象限，牵一发动全身',
    '<b>核心洞察</b>：冻结带变换与滚动带变换只差一个滚动减项；<code>frozenCount=0</code> 退化为单段、逐字等价 → 向后兼容零风险',
    '<b>纯函数 PaneLayout</b>：<code>indexStartToScreen</code>↔<code>screenToIndex</code> 严格互逆，getCellRect 与 hitTest 共用（画的=点的）',
    '<b>freezePanes(rows,cols)</b>：冻结行/列钉住，主区滚动它们不动',
    '<b>四象限渲染</b>：各自 clip 到屏幕矩形防滚动带漫过冻结带 + 冻结分界线',
    '<b>随快照往返</b>：冻结窗格（视口态）进 <code>WorkbookSnapshot.frozenRowCount/ColCount</code>',
  ],
  setup (M, el, log) {
    el.loadWorkbook((wb) => {
      wb.clearSheets()
      const s = new M.Worksheet('M9 · 冻结', { rowCount: 60, colCount: 26, styleSheet: wb.styleSheet })
      for (let c = 0; c < 26; c++) s.getCell(0, c).value('C' + c).style({ bold: true, backColor: 'rgba(90,140,230,0.20)' })
      for (let rr = 0; rr < 60; rr++) s.getCell(rr, 0).value('R' + rr).style({ bold: true, backColor: 'rgba(90,140,230,0.20)' })
      for (let rr = 1; rr < 60; rr++) for (let c = 1; c < 26; c++) s.getCell(rr, c).value(rr * 100 + c)
      wb.appendSheet(s)
    })
    el.freezePanes(2, 1) // 冻结 2 行 1 列
    el.scrollToPixel(600, 400) // 大幅滚动主区，冻结带应钉住
    log('冻结 2 行 1 列，主区滚到 (600,400)')
  },
  checks (M, el) {
    const roundtrip = (row, col) => {
      const rect = el.getCellRect(row, col)
      if (!rect) return false
      const hit = el.hitTestPoint(rect.x + rect.width / 2, rect.y + rect.height / 2)
      return hit && hit.row === row && hit.col === col
    }
    // 冻结格 (0,0) 屏幕位置：再滚一次对比
    const before = el.getCellRect(0, 0)
    el.scrollToPixel(900, 700)
    const after = el.getCellRect(0, 0)
    const stays = Math.abs(before.x - after.x) < 0.5 && Math.abs(before.y - after.y) < 0.5
    const topRow = el.getViewportTopRow()
    const leftCol = el.getViewportLeftColumn()
    return [
      ['冻结行数 = 2', el.getFrozenRowCount() === 2, el.getFrozenRowCount()],
      ['冻结列数 = 1', el.getFrozenColumnCount() === 1, el.getFrozenColumnCount()],
      ['冻结格 (0,0) 滚动后钉住不动', stays === true, 'Δ<0.5px'],
      ['往返命中 冻结角 (0,0)', roundtrip(0, 0), 'ok'],
      ['往返命中 冻结行×冻结列 (1,0)', roundtrip(1, 0), 'ok'],
      ['往返命中 滚动带格', roundtrip(topRow + 2, leftCol + 2), 'ok'],
      ['解冻 → 0/0', (() => { el.unfreezePanes(); const ok = el.getFrozenRowCount() === 0 && el.getFrozenColumnCount() === 0; el.freezePanes(2, 1); return ok })(), 'ok'],
      ['快照带冻结窗格往返', (() => { const snap = el.toSnapshot(); return snap.frozenRowCount === 2 && snap.frozenColCount === 1 })(), '2/1'],
    ]
  },
}
