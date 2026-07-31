/* M5 · 契约兼容门面：setReportModel / JSON 往返 / 边框 / 只读 / 主题 —— 断言同源 verify-m5.mjs */
window.__SPEC__ = {
  id: 'M5',
  title: '契约兼容门面',
  sub: 'setReportModel 灌模型 · getWorkbookJson 往返 · applySelectionBorder 可撤销 · setEditable/setColorScheme',
  tags: ['ReportModel', 'contract-facade'],
  features: [
    '<b>消费方零改门面</b>：wrapper 公共方法 100% 在 <code>&lt;cmx-megasheet&gt;</code> 有对应',
    '<b>setReportModel</b>：按 meta/sheets/grid/cells/fetches 清空重建——列宽/行高/合并/styleClasses/公式/fetchKey 回填',
    '<b>getWorkbookJson↔setWorkbookJson</b>：中性快照往返 + 清撤销栈（返回 Promise）',
    '<b>applySelectionBorder</b>：可撤销，all/outline/inside/top… 逐格精确设边',
    '<b>setCellValues</b>：模式二数据回填，覆盖显示值不入撤销栈，回填后公式重算',
    '<b>setEditable / setColorScheme / getActiveSheet(索引)</b>：只读切换 · 主题别名 · 活动表号',
  ],
  async setup (M, el, log) {
    const model = {
      meta: { reportName: '资产负债表' },
      sheets: [{
        name: '资产负债表',
        grid: {
          rows: 20, cols: 6,
          colWidths: { A: 200 }, rowHeights: { 1: 34 }, merges: ['A1:D1'],
          styleClasses: {
            hdr: { bold: true, hAlign: 'center', backColor: 'rgba(90,140,230,0.20)' },
            money: { formatter: '#,##0.00', hAlign: 'right' },
          },
        },
        cells: {
          A1: { value: '某公司 资产负债表', styleName: 'hdr' },
          A2: { value: '货币资金' }, C2: { value: 620000, styleName: 'money' },
          A3: { value: '应收账款' }, C3: { value: 388000, styleName: 'money' },
          A4: { value: '合计', style: { bold: true } }, C4: { formula: '=SUM(C2:C3)', styleName: 'money' },
          C5: { fetchKey: 'qm.cash', type: 'fetch', formula: '=QM(1)' },
        },
      }, { name: '利润表', grid: { rows: 10, cols: 4 }, cells: { A1: { value: '营业收入' } } }],
      fetches: { 'qm.cash': 99999 },
    }
    el.setReportModel(model)
    el._m5model = model
    log('setReportModel：2 表 + 公式合计 + fetchKey 回填')
  },
  async checks (M, el, log) {
    const bs = el.getActiveSheetObject()
    const rows = []
    rows.push(['setReportModel → 2 表', el.getWorkbook().getSheetCount() === 2, el.getWorkbook().getSheetCount()])
    rows.push(['A1 灌值', String(bs.getValue(0, 0)) === '某公司 资产负债表', String(bs.getValue(0, 0))])
    rows.push(['=SUM(C2:C3) = 1,008,000', bs.getValue(3, 2) === 1008000, bs.getValue(3, 2)])
    rows.push(['fetchKey 回填 99999', bs.getValue(4, 2) === 99999, bs.getValue(4, 2)])
    rows.push(['A1:D1 合并', !!bs.getSpan(0, 0), 'span'])
    rows.push(['列宽 A=200', bs.getColumnWidth(0) === 200, bs.getColumnWidth(0)])
    rows.push(['getReportModel 回原对象', el.getReportModel() === el._m5model, 'identity'])

    // JSON 往返 + 清撤销栈
    el.applySelectionStyle({ italic: true })
    const undoBefore = el.getHistoryState().undo
    await el.setWorkbookJson(el.getWorkbookJson())
    const undoAfter = el.getHistoryState().undo
    rows.push(['JSON 往返前有撤销项', undoBefore > 0, undoBefore])
    rows.push(['setWorkbookJson 清撤销栈 = 0', undoAfter === 0, undoAfter])
    rows.push(['往返后公式仍 1,008,000', el.getActiveSheetObject().getValue(3, 2) === 1008000, el.getActiveSheetObject().getValue(3, 2)])

    // 边框（可撤销）
    el.setSelection(1, 2, 3, 1)
    el.applySelectionBorder('outline', '#c00000', 'medium')
    const borderTop = el.getActiveSheetObject().getStyle(1, 2)?.borders?.top?.style ?? null
    el.undo()
    const borderAfterUndo = el.getActiveSheetObject().getStyle(1, 2)?.borders?.top?.style ?? null
    rows.push(['applySelectionBorder outline=medium', borderTop === 'medium', borderTop])
    rows.push(['undo 撤回边框', borderAfterUndo === null, String(borderAfterUndo)])

    // setCellValues 回填 + 公式重算
    el.setCellValues({ C2: '700000' })
    rows.push(['setCellValues C2 = 700000', el.getActiveSheetObject().getValue(1, 2) === 700000, el.getActiveSheetObject().getValue(1, 2)])
    rows.push(['回填后 C4 重算 1,088,000', el.getActiveSheetObject().getValue(3, 2) === 1088000, el.getActiveSheetObject().getValue(3, 2)])

    // 只读 / 主题 / 活动表号
    el.setEditable(false)
    rows.push(['setEditable(false)', el.isEditable() === false, String(el.isEditable())])
    el.setColorScheme('dark')
    rows.push(['setColorScheme("dark")', el.getTheme() === 'dark', el.getTheme()])
    el.setColorScheme('light') // 复原演示
    el.setActiveSheet(1)
    rows.push(['getActiveSheet() → 索引 number', el.getActiveSheet() === 1 && typeof el.getActiveSheet() === 'number', el.getActiveSheet()])
    el.setActiveSheet(0)
    log('契约门面全过')
    return rows
  },
}
