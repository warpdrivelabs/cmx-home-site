/* M1 · render 层：几何/视口/绘制 —— getCellRect ↔ hitTest 严格互逆是地基 */
window.__SPEC__ = {
  id: 'M1',
  title: 'render 层 · 几何 / 视口 / 绘制',
  sub: '轴度量前缀和 · getCellRect↔hitTest 往返 · 视口虚拟化 · canvas 自绘 + 滚动条',
  tags: ['AxisMetrics', 'Viewport', 'SheetGeometry', 'SheetRenderer'],
  features: [
    '<b>轴度量</b> <code>AxisMetrics</code>：行/列像素前缀和 + 二分查找坐标↔索引，O(log n)，隐藏行列计 0',
    '<b>几何契约核心</b>：<code>getCellRect</code>（跨合并+缩放）· <code>hitTestPoint(x,y)</code> · <code>getViewportTop/Bottom/Left/Right</code>',
    '<b>关键不变式</b>：任一格矩形内的点必命中回该格——跨滚动/缩放/隐藏成立。徽标叠层与拖拽落格的地基',
    '<b>视口虚拟化</b>：只画可见区，大表（500×40）只绘视口内的格',
    '<b>canvas 自绘滚动条</b>：非原生 DOM，延续 outline「画的=点的」纯函数共享',
    '<b>showCell</b>：把任意格滚动进视口（供 findAndSelect / 属性面板联动）',
  ],
  setup (M, el) {
    el.loadWorkbook((wb) => {
      wb.clearSheets()
      const s = new M.Worksheet('M1 · 几何', { rowCount: 500, colCount: 40, styleSheet: wb.styleSheet })
      for (let c = 0; c < 40; c++) s.getCell(0, c).value('C' + c).style({ bold: true, backColor: 'rgba(90,140,230,0.18)' })
      for (let r = 1; r < 500; r++) {
        s.getCell(r, 0).value('R' + r).style({ bold: true })
        for (let c = 1; c < 40; c++) s.getCell(r, c).value(r * 100 + c)
      }
      wb.appendSheet(s)
    })
    el.setSelection(0, 0, 1, 1)
  },
  checks (M, el) {
    const roundtrip = (row, col) => {
      const rect = el.getCellRect(row, col)
      if (!rect) return false
      const hit = el.hitTestPoint(rect.x + rect.width / 2, rect.y + rect.height / 2)
      return hit && hit.row === row && hit.col === col
    }
    const r0 = el.getCellRect(0, 0)
    // 滚动前后：滚一段，可见范围应变化
    const topBefore = el.getViewportTopRow()
    el.scrollToPixel(0, 2000)
    const topAfter = el.getViewportTopRow()
    // 滚回顶部做往返
    el.scrollToPixel(0, 0)
    const sb = el.getScrollbarState()
    return [
      ['getCellRect(0,0) 有正尺寸', !!r0 && r0.width > 0 && r0.height > 0, Math.round(r0.width) + '×' + Math.round(r0.height)],
      ['往返命中 A1 (0,0)', roundtrip(0, 0), 'ok'],
      ['往返命中 (5,5)', roundtrip(5, 5), 'ok'],
      ['往返命中 (20,10)', roundtrip(20, 10), 'ok'],
      ['viewport top 初始 = 0', topBefore === 0, topBefore],
      ['滚动后 viewport top 前移', topAfter > topBefore, topBefore + '→' + topAfter],
      ['viewport 右列 > 左列', el.getViewportRightColumn() > el.getViewportLeftColumn(), el.getViewportLeftColumn() + '..' + el.getViewportRightColumn()],
      ['大表出现竖滚动条', sb.vertical === true, String(sb.vertical)],
      ['showCell(300,20) 不抛错', (() => { el.showCell(300, 20); return true })(), 'ok'],
      ['showCell 后往返命中', (() => { el.showCell(300, 20); return roundtrip(300, 20) })(), 'ok'],
    ]
  },
}
