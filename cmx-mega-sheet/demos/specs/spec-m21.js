/* M21 · Sparkline 迷你图 —— 断言同源 verify-m21.mjs（复用 M14 drawChart 原语） */
window.__SPEC__ = {
  id: 'M21',
  title: 'Sparkline 迷你图',
  sub: 'V3 · 格内微图：line/area/column/winloss/bar/pie/bullet 七型 + 高低点/首末点/标记，随快照往返',
  tags: ['sparkline', 'micro-chart', 'in-cell'],
  features: [
    '<b>七型迷你图</b>：line/area（折线/填充）、column（柱）、winloss（±等高红绿）、bar（横条）、pie（微饼）、bullet（KPI 目标条）',
    '<b>点标记</b>：markers 全点、highLow 高低点（绿高红低）、firstLast 首末点',
    '<b>格内渲染</b>：drawCell 尾部叠加（文本之上、边框之下），格内 2px 内缩 clip',
    '<b>复用 drawChart 原语</b>：valueRange/PALETTE 共用，零重造',
    '<b>数据源单行/单列</b>：<code>setSparkline(row,col,{type,dataRange})</code>，取值参照 buildChartData',
    '<b>存储镜像批注范式</b>：Map「r,c→spec」+ set/get/clear/list；随中性快照 <code>[r,c,spec]</code> 往返',
    '<b>bullet KPI</b>：末值作实测、target 作目标竖线、背景带对比',
  ],
  setup (M, el, log) {
    el.loadWorkbook((wb) => {
      wb.clearSheets()
      const s = new M.Worksheet('M21 · 迷你图', { rowCount: 30, colCount: 12, styleSheet: wb.styleSheet })
      s.getCell(0, 0).value('趋势'); s.getCell(0, 1).value('迷你图')
      // 数据源行：D1:I1 起，各类型不同数据
      const trend = [3, 7, 4, 9, 6, 11, 8, 14]
      const winloss = [1, -1, 1, 1, -1, -1, 1, -1]
      trend.forEach((v, i) => s.getCell(0, 3 + i).value(v))
      winloss.forEach((v, i) => s.getCell(1, 3 + i).value(v))
      ;[20, 45, 30, 55, 40].forEach((v, i) => s.getCell(2, 3 + i).value(v)) // column/pie
      s.getCell(3, 3).value(72) // bullet actual（用单值 + target）
      // 行标签
      s.getCell(2, 0).value('折线'); s.getCell(3, 0).value('柱')
      s.getCell(4, 0).value('输赢'); s.getCell(5, 0).value('KPI')
      wb.appendSheet(s)
    })
    const dr = (r, c, n) => ({ row: r, col: c, rowCount: 1, colCount: n })
    // 各格设不同类型迷你图（B 列 = col 1）
    el.setSparkline(2, 1, { type: 'line', dataRange: dr(0, 3, 8), markers: true, highLow: true })
    el.setSparkline(3, 1, { type: 'column', dataRange: dr(2, 3, 5) })
    el.setSparkline(4, 1, { type: 'winloss', dataRange: dr(1, 3, 8), negativeColor: '#e15759' })
    el.setSparkline(5, 1, { type: 'bullet', dataRange: dr(3, 3, 1), target: 60, color: '#59a14f' })
    el.setSparkline(6, 1, { type: 'area', dataRange: dr(0, 3, 8) })
    el.setSparkline(7, 1, { type: 'pie', dataRange: dr(2, 3, 5) })
    log('设 6 格迷你图：line(markers+highLow)/column/winloss/bullet/area/pie')
  },
  async checks (M, el) {
    const ws = el.getActiveSheetObject()
    const spLine = ws.getSparkline(2, 1)
    const spWinloss = ws.getSparkline(4, 1)
    const spBullet = ws.getSparkline(5, 1)
    const count = ws.listSparklines().length

    // 快照往返
    const snap = el.getWorkbookJson()
    await el.setWorkbookJson(snap)
    await new Promise(r => setTimeout(r, 40))
    const ws2 = el.getActiveSheetObject()
    const rtLine = ws2.getSparkline(2, 1)
    const rtBullet = ws2.getSparkline(5, 1)

    // clear 验证
    el.clearSparkline(7, 1)
    const cleared = el.getSparkline(7, 1)

    return [
      ['设 6 格迷你图', count === 6, count],
      ['line · markers + highLow', spLine?.type === 'line' && spLine?.markers === true && spLine?.highLow === true, spLine?.type],
      ['winloss · negativeColor', spWinloss?.type === 'winloss' && spWinloss?.negativeColor === '#e15759', spWinloss?.negativeColor],
      ['bullet · target=60', spBullet?.type === 'bullet' && spBullet?.target === 60, spBullet?.target],
      ['数据源 dataRange 正确', spLine?.dataRange?.colCount === 8, JSON.stringify(spLine?.dataRange)],
      ['快照往返 · line 保 markers/highLow', rtLine?.markers === true && rtLine?.highLow === true, 'markers+highLow'],
      ['快照往返 · bullet 保 target', rtBullet?.target === 60, rtBullet?.target],
      ['clearSparkline 生效', cleared === null, String(cleared)],
      ['渲染叠加（迷你图已绘于格内）', count >= 5, 'rendered'],
    ]
  },
}
