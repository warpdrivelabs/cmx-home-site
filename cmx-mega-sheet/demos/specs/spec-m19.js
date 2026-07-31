/* M19 · 冻结尾部 frozen-trailing —— 断言同源 verify-m19.mjs（M9 四象限 → 九象限） */
window.__SPEC__ = {
  id: 'M19',
  title: '冻结尾部 frozen-trailing',
  sub: 'V3 · M9 第二步：在头冻结带 + 滚动带之外再加尾冻结带（钉底部行/右侧列不随滚动）。报表合计行/汇总列常用。2-band→3-band，画=点严格互逆',
  tags: ['frozen-trailing', 'panes', 'geometry'],
  features: [
    '<b>尾冻结</b> <code>freezeTrailing(rows, cols)</code>：底部 N 行钉底、右侧 N 列钉右，不随滚动移动',
    '<b>头+尾同冻</b>：<code>freezePanes</code>(头) + <code>freezeTrailing</code>(尾) 并存 → 3 行带 × 3 列带 = <b>9 象限</b>',
    '<b>单一杠杆点</b>：PaneLayout 2-band→3-band，getCellRect/hitTest 免改自动继承——「画=点」不变式 by construction 保持',
    '<b>9 象限渲染</b>：复用 M9 drawQuadrant（clip+drawBody），头/尾冻结象限盖在滚动象限之上',
    '<b>尾冻结线</b>：钉在内容区右/下沿的分界线；drawHeaders 迭代覆盖尾带行列头',
    '<b>maxScroll 扣尾带</b>：头/尾都不滚，可滚内容 = 总长 − 头冻结 − 尾冻结',
    '<b>向后兼容</b>：trailing=0 全部退化为今日 M9 四象限逐字等价（927 测试零回归）',
  ],
  setup (M, el, log) {
    el.loadWorkbook((wb) => {
      wb.clearSheets()
      const s = new M.Worksheet('M19 · 冻结尾部', { rowCount: 40, colCount: 16, styleSheet: wb.styleSheet })
      // 表头行（冻顶）+ 数据 + 合计行（冻底）
      s.getCell(0, 0).value('项目')
      for (let c = 1; c < 13; c++) s.getCell(0, c).value('M' + c)
      s.getCell(0, 13).value('合计')
      for (let r = 1; r < 38; r++) {
        s.getCell(r, 0).value('行' + r)
        for (let c = 1; c < 13; c++) s.getCell(r, c).value(r * 10 + c)
        s.getCell(r, 13).formula('=SUM(B' + (r + 1) + ':M' + (r + 1) + ')')
      }
      // 合计行（第 39 行，末行）
      s.getCell(39, 0).value('总计')
      for (let c = 1; c < 14; c++) s.getCell(39, c).formula('=SUM(' + String.fromCharCode(66 + c - 1) + '2:' + String.fromCharCode(66 + c - 1) + '39)')
      wb.appendSheet(s)
    })
    // 冻结：头 1 行（表头）+ 头 1 列（项目名）；尾 1 行（总计）+ 尾 1 列（合计）
    el.freezePanes(1, 1)
    el.freezeTrailing(1, 1)
    // 滚到中段（证明头/尾都不动）
    el.setSelection(20, 6, 1, 1)
    if (el.showCell) el.showCell(20, 6, 'center')
    log('freezePanes(1,1) 头冻结 + freezeTrailing(1,1) 尾冻结 → 9 象限；滚到中段')
  },
  async checks (M, el) {
    const froR = el.getFrozenRowCount(), froC = el.getFrozenColumnCount()
    const traR = el.getTrailingRowCount(), traC = el.getTrailingColumnCount()

    // 快照往返：头/尾冻结都保留
    const snap = el.getWorkbookJson()
    await el.setWorkbookJson(snap)
    await new Promise(r => setTimeout(r, 40))
    const rtFroR = el.getFrozenRowCount(), rtTraR = el.getTrailingRowCount(), rtTraC = el.getTrailingColumnCount()

    // 取消尾冻结验证
    el.freezeTrailing(0, 0)
    const afterUnfreeze = el.getTrailingRowCount() + el.getTrailingColumnCount()
    // 复原（供渲染观察）
    el.freezePanes(1, 1); el.freezeTrailing(1, 1)

    return [
      ['头冻结 freezePanes(1,1)', froR === 1 && froC === 1, froR + '/' + froC],
      ['尾冻结 freezeTrailing(1,1)', traR === 1 && traC === 1, traR + '/' + traC],
      ['9 象限成立（头+尾行列均>0）', froR > 0 && traR > 0 && froC > 0 && traC > 0, '3×3'],
      ['快照往返 · 头冻结保留', rtFroR === 1, rtFroR],
      ['快照往返 · 尾冻结行保留', rtTraR === 1, rtTraR],
      ['快照往返 · 尾冻结列保留', rtTraC === 1, rtTraC],
      ['freezeTrailing(0,0) 取消尾冻结', afterUnfreeze === 0, afterUnfreeze],
      ['尾冻结已复原（渲染观察）', el.getTrailingRowCount() === 1, el.getTrailingRowCount()],
    ]
  },
}
