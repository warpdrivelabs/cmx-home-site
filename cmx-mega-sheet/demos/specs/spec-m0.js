/* M0 · core 数据模型层（无渲染、无 DOM）—— 坐标/区域/稀疏存储/样式/单元格/工作表/工作簿 */
window.__SPEC__ = {
  id: 'M0',
  title: 'core 数据模型层',
  sub: '坐标 A1↔索引 · 区域代数 · 稀疏存储 · 命名样式级联 · 工作表/工作簿',
  tags: ['address', 'Range', 'SparseMatrix', 'StyleSheet', 'Worksheet'],
  features: [
    '<b>坐标基元</b>：<code>colToLabel</code>/<code>labelToCol</code>/<code>parseAddr</code>/<code>parseRange</code>——A1 ↔ 行列索引互转',
    '<b>区域代数</b> <code>Range</code>：不可变矩形，包含/相交/交集/包围并/平移/遍历',
    '<b>稀疏存储</b> <code>SparseMatrix</code>：空格零成本，行列增删同步搬移槽位',
    '<b>命名样式级联</b> <code>StyleSheet</code>：cell &gt; 行 &gt; 列 &gt; sheet 四级解析',
    '<b>工作表</b>：值/公式/样式读写、合并 span、行列增删、链式 <code>CellRange</code>',
    '<b>工作簿</b>：多表集合、活动表、事件、命令/撤销管理器',
  ],
  setup (M, el) {
    el.loadWorkbook((wb) => {
      wb.clearSheets()
      wb.styleSheet.define('hdr', { bold: true, backColor: 'rgba(90,140,230,0.18)', hAlign: 'center' })
      wb.styleSheet.define('money', { formatter: '#,##0.00', hAlign: 'right' })
      const s = new M.Worksheet('M0 · 数据模型', { rowCount: 16, colCount: 6, styleSheet: wb.styleSheet })
      s.setColumnWidth(0, 150); s.setColumnWidth(1, 120); s.setColumnWidth(2, 120)
      s.getCell(0, 0).value('科目').style({ styleName: 'hdr' })
      s.getCell(0, 1).value('借方').style({ styleName: 'hdr' })
      s.getCell(0, 2).value('贷方').style({ styleName: 'hdr' })
      ;[['现金', 12000, 0], ['银行存款', 88000, 0], ['应付账款', 0, 45000], ['实收资本', 0, 55000]]
        .forEach(([n, dr, cr], i) => {
          const r = i + 1
          s.getCell(r, 0).value(n)
          s.getCell(r, 1).value(dr).style({ styleName: 'money' })
          s.getCell(r, 2).value(cr).style({ styleName: 'money' })
        })
      s.getCell(5, 0).value('合计').style({ bold: true })
      s.getCell(5, 1).value(100000).style({ styleName: 'money', bold: true })
      s.getCell(5, 2).value(100000).style({ styleName: 'money', bold: true })
      s.addSpan(7, 0, 1, 3) // 合并演示
      s.getCell(7, 0).value('（此行 A8:C8 为合并单元格）').style({ hAlign: 'center', foreColor: '#7a8296' })
      wb.appendSheet(s)
    })
  },
  checks (M, el) {
    const ws = el.getActiveSheetObject()
    // 坐标基元
    const addr = M.parseAddr('C7')
    const rng = M.parseRange('B2:D5') // {r1,c1,r2,c2}
    const rngRows = rng.r2 - rng.r1 + 1, rngCols = rng.c2 - rng.c1 + 1
    // 区域代数
    const a = new M.Range(1, 1, 3, 3), b = new M.Range(2, 2, 3, 3)
    const inter = a.intersect(b)
    // 样式级联（sheet默认 < 列 < 行 < 单元格）
    const moneyStyle = ws.getResolvedStyle(1, 1)
    return [
      ['colToLabel(26) → AA', M.colToLabel(26) === 'AA', M.colToLabel(26)],
      ['labelToCol("AA") → 26', M.labelToCol('AA') === 26, M.labelToCol('AA')],
      ['parseAddr("C7") → {6,2}', addr.row === 6 && addr.col === 2, addr.row + ',' + addr.col],
      ['parseRange("B2:D5") 4×3', rngRows === 4 && rngCols === 3, rngRows + '×' + rngCols],
      ['Range.containsCell(2,2)', a.containsCell(2, 2) === true, 'true'],
      ['Range 相交交集 2×2', inter && inter.rowCount === 2 && inter.colCount === 2, inter ? inter.rowCount + '×' + inter.colCount : 'null'],
      ['稀疏读值 银行存款=88000', ws.getValue(2, 1) === 88000, ws.getValue(2, 1)],
      ['命名样式级联 formatter', moneyStyle.formatter === '#,##0.00', moneyStyle.formatter],
      ['合并 span A8:C8 = 1×3', (() => { const sp = ws.getSpan(7, 0); return sp && sp.rowCount === 1 && sp.colCount === 3 })(), '1×3'],
      ['工作簿表数 = 1', el.getWorkbook().getSheetCount() === 1, el.getWorkbook().getSheetCount()],
      ['活动表名', ws.name() === 'M0 · 数据模型', ws.name()],
    ]
  },
}
