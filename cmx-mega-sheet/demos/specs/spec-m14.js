/* M14 · 浮动对象层：图表/图片/形状/批注 —— 断言同源 verify-m14.mjs */
window.__SPEC__ = {
  id: 'M14',
  title: '浮动对象层 · 图表/图片/形状/批注',
  sub: '脱离网格流、按几何锚定的对象层 · 手写轻量图表（零依赖）· 滚动/缩放/冻结自动跟随',
  tags: ['FloatingLayout', 'drawChart', 'comments'],
  features: [
    '<b>浮动对象基座</b>：<code>floatingObjects[]</code>（image/chart/shape，双格锚点 fromRow/Col→toRow/Col + dx/dy）',
    '<b>几何锚定</b> <code>resolveObjectRect</code>：双格锚点经 getCellRect 换算 → 滚动/缩放/冻结象限<b>自动跟随</b>（复用 M9 几何）',
    '<b>手写轻量图表</b> <code>drawChart</code>（零依赖）：column/bar/line/area/pie 五类 + 8 色板，随格值实时取数',
    '<b>形状</b>：矩形/椭圆/线，fill/stroke',
    '<b>批注</b>：格右上角红三角，点击弹框（shadow DOM）',
    '<b>随快照往返</b>：<code>comments</code> + <code>floatingObjects</code>',
  ],
  setup (M, el, log) {
    el.loadWorkbook((wb) => {
      wb.clearSheets()
      const s = new M.Worksheet('M14 · 浮动对象', { rowCount: 25, colCount: 12, styleSheet: wb.styleSheet })
      s.setColumnWidth(0, 80)
      const data = [['季度', '销量'], ['Q1', 30], ['Q2', 55], ['Q3', 40], ['Q4', 70]]
      for (let i = 0; i < data.length; i++) { s.getCell(i, 0).value(data[i][0]); s.getCell(i, 1).value(data[i][1]) }
      wb.appendSheet(s)
    })
    const ws = el.getActiveSheetObject()
    // 柱状图（锚 D2:I12），数据源 A1:B5
    el._chartId = el.insertChart(
      { fromRow: 1, fromCol: 3, toRow: 11, toCol: 8 },
      { chartType: 'column', dataRange: { row: 0, col: 0, rowCount: 5, colCount: 2 }, title: '季度销量', firstRowHeader: true, firstColHeader: true }
    )
    // 椭圆形状（锚 D14:F18）
    el.insertShape({ fromRow: 13, fromCol: 3, toRow: 17, toCol: 5 }, { type: 'ellipse', fill: 'rgba(90,140,230,0.25)', stroke: '#5a8ce6' })
    // 批注
    el.addComment(1, 1, { text: '此季度需复核', author: '财务' })
    el.setSelection(1, 1, 1, 1)
    log('插柱状图 + 椭圆 + B2 批注')
  },
  checks (M, el) {
    const ws = el.getActiveSheetObject()
    const geoRect = M.resolveObjectRect({ fromRow: 1, fromCol: 3, toRow: 11, toCol: 8 }, (rr, cc) => el.getCellRect(rr, cc), 1)
    ws.setValue(2, 1, 99) // Q2 55→99：图表实时取数应反映
    return [
      ['图表已插入', !!el._chartId, 'id'],
      ['图表对象 kind=chart', ws.getFloatingObject(el._chartId)?.kind === 'chart', ws.getFloatingObject(el._chartId)?.kind],
      ['浮动对象 2 个（图表+形状）', el.listFloatingObjects().length === 2, el.listFloatingObjects().length],
      ['批注文本', ws.getComment(1, 1)?.text === '此季度需复核', ws.getComment(1, 1)?.text],
      ['图表几何锚定有尺寸', geoRect.width > 100 && geoRect.height > 100, Math.round(geoRect.width) + '×' + Math.round(geoRect.height)],
      ['图表矩形定位 (x,y>0)', geoRect.x > 0 && geoRect.y > 0, Math.round(geoRect.x) + ',' + Math.round(geoRect.y)],
      ['数据源可更新 (Q2=99)', ws.getValue(2, 1) === 99, ws.getValue(2, 1)],
      ['浮动对象随快照往返', (() => { const snap = el.toSnapshot(); el.fromSnapshot(snap); return el.listFloatingObjects().length === 2 })(), 'ok'],
    ]
  },
}
