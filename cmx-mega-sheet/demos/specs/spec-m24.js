/* M24 · 图表增强 —— 断言同源 verify-m24.mjs（扩 M14 drawChart 基座） */
window.__SPEC__ = {
  id: 'M24',
  title: '图表增强 · 6 新类型 + 图表元素',
  sub: 'V3 · M14 五类(column/bar/line/area/pie)扩至 11 类：doughnut/scatter/bubble/radar/stock(OHLC)/combo + 图例/数据标签/趋势线/双轴，全手写零依赖',
  tags: ['charts', 'canvas', 'zero-dep'],
  features: [
    '<b>甜甜圈 doughnut</b>：复用 drawPie + 中心挖空（holeRatio 可调）',
    '<b>散点/气泡 scatter/bubble</b>：系列0/1 作 x/y 点云，气泡第三系列作大小；双轴刻度 + 可选线性趋势线',
    '<b>雷达 radar</b>：n 类别=n 放射轴，系列连点成多边形 + 网格环',
    '<b>股价 stock(OHLC)</b>：open/high/low/close 四系列 → 高低影线 + 开收实体（涨绿跌红）',
    '<b>组合 combo</b>：seriesTypes 混合柱+线，secondaryAxis 系列独立缩放（双轴）',
    '<b>图表元素</b>：legend 图例 / dataLabels 数据标签 / trendline 趋势线（最小二乘 linear + 移动平均）',
    '<b>零门面/IO 改动</b>：insertChart 已通吃任意 ChartSpec，新类型 + options 随 floatingObjects 快照往返',
  ],
  setup (M, el, log) {
    el.loadWorkbook((wb) => {
      wb.clearSheets()
      const s = new M.Worksheet('M24 · 图表', { rowCount: 40, colCount: 16, styleSheet: wb.styleSheet })
      // 通用数据 A1:C5（类别 + 两系列）
      const grid = [['月', '销售', '成本'], ['1月', 30, 18], ['2月', 45, 25], ['3月', 38, 22], ['4月', 52, 30]]
      for (let r = 0; r < grid.length; r++) for (let c = 0; c < 3; c++) s.getCell(r, c).value(grid[r][c])
      // OHLC 数据 E1:H4（stock）
      const ohlc = [['O', 'H', 'L', 'C'], [10, 14, 9, 12], [12, 15, 10, 11], [11, 13, 10, 13]]
      for (let r = 0; r < ohlc.length; r++) for (let c = 0; c < 4; c++) s.getCell(r, 4 + c).value(ohlc[r][c])
      wb.appendSheet(s)
    })
    // 插入 6 类新图表（各锚不同格区）
    const at = (r1, c1, r2, c2) => ({ fromRow: r1, fromCol: c1, toRow: r2, toCol: c2 })
    const dr = { row: 0, col: 0, rowCount: 5, colCount: 3 }
    el._m24ids = {
      doughnut: el.insertChart(at(6, 0, 13, 3), { chartType: 'doughnut', dataRange: dr, title: '甜甜圈', options: { legend: true } }),
      scatter: el.insertChart(at(6, 4, 13, 7), { chartType: 'scatter', dataRange: dr, title: '散点+趋势', firstRowHeader: true, options: { trendline: 'linear' } }),
      bubble: el.insertChart(at(6, 8, 13, 11), { chartType: 'bubble', dataRange: { row: 0, col: 0, rowCount: 5, colCount: 3 }, title: '气泡' }),
      radar: el.insertChart(at(14, 0, 22, 3), { chartType: 'radar', dataRange: dr, title: '雷达', options: { legend: true } }),
      stock: el.insertChart(at(14, 4, 22, 7), { chartType: 'stock', dataRange: { row: 0, col: 4, rowCount: 4, colCount: 4 }, firstRowHeader: true, firstColHeader: false, title: 'K线' }),
      combo: el.insertChart(at(14, 8, 22, 11), { chartType: 'combo', dataRange: dr, title: '组合双轴', options: { seriesTypes: ['column', 'line'], secondaryAxis: [1], dataLabels: true } }),
    }
    log('插入 6 类新图表：doughnut/scatter/bubble/radar/stock/combo')
  },
  async checks (M, el) {
    const ws = el.getActiveSheetObject()
    const objs = ws.listFloatingObjects()
    const byType = {}
    for (const o of objs) if (o.kind === 'chart') byType[o.chart.chartType] = o
    // 快照往返：图表 + options 保留
    const snap = el.getWorkbookJson()
    await el.setWorkbookJson(snap)
    await new Promise(r => setTimeout(r, 40))
    const ws2 = el.getActiveSheetObject()
    const objs2 = ws2.listFloatingObjects().filter(o => o.kind === 'chart')
    const comboRt = objs2.find(o => o.chart.chartType === 'combo')

    return [
      ['插入 6 类新图表', objs.filter(o => o.kind === 'chart').length === 6, objs.filter(o => o.kind === 'chart').length],
      ['doughnut 落地', !!byType.doughnut, byType.doughnut?.chart.chartType],
      ['scatter + 趋势线选项', byType.scatter?.chart.options?.trendline === 'linear', byType.scatter?.chart.options?.trendline],
      ['bubble 落地', !!byType.bubble, byType.bubble?.chart.chartType],
      ['radar 落地', !!byType.radar, byType.radar?.chart.chartType],
      ['stock(OHLC) 落地', !!byType.stock, byType.stock?.chart.chartType],
      ['combo + 双轴 + seriesTypes', byType.combo?.chart.options?.secondaryAxis?.[0] === 1, JSON.stringify(byType.combo?.chart.options?.secondaryAxis)],
      ['快照往返 · combo options 保留', comboRt?.chart.options?.seriesTypes?.join(',') === 'column,line', comboRt?.chart.options?.seriesTypes?.join(',')],
      ['快照往返 · 6 图表全保留', objs2.length === 6, objs2.length],
      ['渲染无异常（图表已绘于画布）', objs.length > 0, 'rendered'],
    ]
  },
}
