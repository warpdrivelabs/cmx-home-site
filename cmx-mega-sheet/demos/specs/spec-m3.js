/* M3 · 公式引擎：词法→解析→依赖图→拓扑重算→三色环检测 + QM/QC 取数函数 */
window.__SPEC__ = {
  id: 'M3',
  title: '公式引擎',
  sub: 'Pratt 解析 · 依赖图拓扑重算 · 三色环检测(#CIRC!) · QM/QC/JE/FS/REF 取数 · 40+ 内置函数',
  tags: ['Tokenizer', 'Parser', 'Evaluator', 'DependencyGraph', 'FormulaEngine'],
  features: [
    '<b>完整链路</b>：词法 A1 → Pratt 优先级爬升 AST → 面向 CellAccessor 求值 → 依赖图拓扑重算',
    '<b>增量重算</b>：改一格，依赖它的格自动跟随（<code>affectedBy</code> 传递闭包）',
    '<b>三色环检测</b>：循环引用 → <code>#CIRC!</code>（非死循环/爆栈）',
    '<b>错误值体系</b>：<code>#DIV/0!</code> / <code>#VALUE!</code> / <code>#REF!</code> / <code>#CIRC!</code> + IFERROR',
    '<b>取数函数</b> <code>QM/QC/JE/FS/REF</code>：上下文敏感 + volatile，<code>setReportValueMap</code> 按格查表（真值后端算，前端聚合）',
    '<b>evaluateFormula</b>：直接求值不落格，供预览/聚合',
  ],
  setup (M, el, log) {
    el.loadWorkbook((wb) => {
      wb.clearSheets()
      const s = new M.Worksheet('M3 · 公式', { rowCount: 18, colCount: 6, styleSheet: wb.styleSheet })
      s.setColumnWidth(0, 150); s.setColumnWidth(1, 130); s.setColumnWidth(2, 200)
      s.getCell(0, 0).value('项目').style({ bold: true, backColor: 'rgba(90,140,230,0.18)' })
      s.getCell(0, 1).value('金额').style({ bold: true, backColor: 'rgba(90,140,230,0.18)' })
      s.getCell(0, 2).value('公式').style({ bold: true, backColor: 'rgba(90,140,230,0.18)' })
      const money = { formatter: '#,##0.00', hAlign: 'right' }
      ;[['货币资金', 620000], ['应收账款', 388000], ['存货', 240000], ['固定资产', 1500000]]
        .forEach(([n, v], i) => { const r = i + 1; s.getCell(r, 0).value(n); s.getCell(r, 1).value(v).style(money) })
      s.getCell(5, 0).value('资产合计').style({ bold: true })
      s.getCell(5, 1).formula('=SUM(B2:B5)').style({ ...money, bold: true })
      s.getCell(5, 2).value('=SUM(B2:B5)').style({ foreColor: '#7a8296' })
      s.getCell(7, 0).value('取数 QM(1)').style({ bold: true })
      s.getCell(7, 1).formula('=QM(1)').style(money)
      s.getCell(7, 2).value('QM 按格查 valueMap → 后端真值').style({ foreColor: '#7a8296' })
      s.getCell(9, 0).value('IFERROR(1/0)').style({ bold: true })
      s.getCell(9, 1).formula('=IFERROR(1/0,"—")')
      wb.appendSheet(s)
    })
    // QM 取数：按格喂后端真值（B8 = 资产合计所在 sheet 的取数格）
    el.setReportValueMap({ 'B8': 99999 })
    el.recalc()
    log('铺公式 + 灌 valueMap，QM(1)@B8 = 99999')
  },
  checks (M, el) {
    const ws = el.getActiveSheetObject()
    const sumBefore = ws.getValue(5, 1)
    // 改一个明细 → 合计增量跟随
    ws.setValue(1, 1, 700000) // 货币资金 620000 → 700000（+80000）
    el.recalc()
    const sumAfter = ws.getValue(5, 1)
    return [
      ['SUM(B2:B5) = 2,748,000', sumBefore === 2748000, sumBefore],
      ['evaluateFormula("=1+2*3") = 7', el.evaluateFormula('=1+2*3') === 7, el.evaluateFormula('=1+2*3')],
      ['运算符优先级 (1+2)*3 = 9', el.evaluateFormula('=(1+2)*3') === 9, el.evaluateFormula('=(1+2)*3')],
      ['幂右结合 2^3^2 = 512', el.evaluateFormula('=2^3^2') === 512, el.evaluateFormula('=2^3^2')],
      ['IF/比较 → "大"', el.evaluateFormula('=IF(5>3,"大","小")') === '大', el.evaluateFormula('=IF(5>3,"大","小")')],
      ['IFERROR(1/0) → "—"', ws.getValue(9, 1) === '—', ws.getValue(9, 1)],
      ['#DIV/0! 裸除', String(el.evaluateFormula('=1/0')).indexOf('DIV') >= 0, el.evaluateFormula('=1/0')],
      ['ROUND(2.5,0) 半远离零 = 3', el.evaluateFormula('=ROUND(2.5,0)') === 3, el.evaluateFormula('=ROUND(2.5,0)')],
      ['QM(1)@B8 取数 = 99999', ws.getValue(7, 1) === 99999, ws.getValue(7, 1)],
      ['改明细 → 合计增量跟随 2,828,000', sumAfter === 2828000, sumAfter],
    ]
  },
}
