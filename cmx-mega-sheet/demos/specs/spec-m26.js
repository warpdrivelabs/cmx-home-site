/* M26 · CSV 导入导出 + 数据工具 —— 断言同源 verify-m26.mjs */
window.__SPEC__ = {
  id: 'M26',
  title: 'CSV 导入导出 + 数据工具',
  sub: 'V3 · Excel 现代必备：RFC-4180 引号转义 CSV（分隔符可选/BOM）+ 文本分列 / 删除重复 / 合并计算三件数据工具（均可撤销）',
  tags: ['csv', 'data-tools', 'io'],
  features: [
    '<b>CSV 导出</b> <code>exportCsv({delimiter,eol,bom})</code>：含逗号/引号/换行的字段自动包引号并 <code>"</code>→<code>""</code>；可选 UTF-8 BOM（Excel 中文不乱码）',
    '<b>CSV 导入</b> <code>importCsv(text)</code>：解析引号内逗号/换行/双引号转义，数字串自动转数，落格可撤销',
    '<b>文本分列</b> <code>textToColumns({delimiter | fixedWidths})</code>：一列按分隔符或定宽拆到右侧多列',
    '<b>删除重复</b> <code>removeDuplicates({keyCols,hasHeader})</code>：按键列去重、保留首现、行压实、返回删除计数',
    '<b>合并计算</b> <code>consolidate(target, sources[], {func,byLabel})</code>：多区域按位置/分类 sum/average/max… 聚合',
    '<b>复用 TSV 状态机</b>：CSV = Clipboard 的 parseTSV 换分隔符 + 引号规则；数据工具走 <code>SnapshotCommand</code> 自动 undo',
    '<b>零依赖纯逻辑</b>：<code>io/csv.ts</code> 无 DOM 可 Node 单测；与内部剪贴板 TSV/HTML 互通',
  ],
  setup (M, el, log) {
    el.loadWorkbook((wb) => {
      wb.clearSheets()
      const s = new M.Worksheet('M26 · 数据工具', { rowCount: 40, colCount: 14, styleSheet: wb.styleSheet })
      s.getCell(0, 0).value('CSV 导入 →'); s.getCell(5, 0).value('文本分列 →'); s.getCell(9, 0).value('删除重复 →')
      s.getCell(0, 8).value('销售'); s.getCell(0, 9).value('Q1'); s.getCell(0, 10).value('Q2')
      wb.appendSheet(s)
    })
    // CSV 导入：含引号逗号 + 数字
    const csv = 'name,region,amount\n"Acme, Inc",East,1200\nBeta,West,800'
    el.importCsv(csv, { row: 1, col: 0 })
    // 文本分列："x;y;z" → 3 列
    const ws = el.getActiveSheetObject()
    ws.setValue(6, 0, 'x;y;z')
    el.textToColumns({ delimiter: ';' }, { row: 6, col: 0, rowCount: 1, colCount: 1 })
    // 删除重复：A/A/B/A → 保 A,B
    ;['a', 'a', 'b', 'a'].forEach((v, i) => ws.setValue(10 + i, 0, v))
    el._m26removed = el.removeDuplicates({}, { row: 10, col: 0, rowCount: 4, colCount: 1 })
    // 合并计算：两区求和到 I5
    ;[[0, 8, '区'], [1, 8, 10], [2, 8, 20]].forEach(([r, c, v]) => ws.setValue(r, c, v))
    ;[[0, 11, '区'], [1, 11, 5], [2, 11, 7]].forEach(([r, c, v]) => ws.setValue(r, c, v))
    el.consolidate({ row: 4, col: 8 }, [{ row: 1, col: 8, rowCount: 2, colCount: 1 }, { row: 1, col: 11, rowCount: 2, colCount: 1 }], { func: 'sum' })
    log('importCsv + textToColumns + removeDuplicates(' + el._m26removed + ') + consolidate 已施用')
  },
  async checks (M, el) {
    const ws = el.getActiveSheetObject()
    // CSV 导入落格
    const impRegion = ws.getValue(2, 0)  // "Acme, Inc"（引号内逗号保真）
    const impAmount = ws.getValue(2, 2)  // 1200（数字串转数）
    // 导出往返
    const csvOut = el.exportCsv({ range: { row: 1, col: 0, rowCount: 3, colCount: 3 } })
    const parsed = M.parseCsv(csvOut)
    const roundTrip = parsed[1] && parsed[1][0] === 'Acme, Inc' // 含逗号字段往返保真
    // 文本分列
    const t2c = ws.getValue(6, 0) + ',' + ws.getValue(6, 1) + ',' + ws.getValue(6, 2)
    // 删除重复
    const dedup = [ws.getValue(10, 0), ws.getValue(11, 0), ws.getValue(12, 0)]
    // 合并计算
    const consol = [ws.getValue(4, 8), ws.getValue(5, 8)] // 10+5=15, 20+7=27
    // CSV serialize 转义
    const escCsv = (() => { const w = new M.Worksheet('t', { rowCount: 2, colCount: 2 }); w.setValue(0, 0, 'a,b'); w.setValue(0, 1, 'c"d'); return M.serializeCsv(w, new M.Range(0, 0, 1, 2)) })()

    return [
      ['CSV 导入 · 引号内逗号保真', impRegion === 'Acme, Inc', impRegion],
      ['CSV 导入 · 数字串转数', impAmount === 1200, impAmount],
      ['CSV 导出往返 · 含逗号字段保真', roundTrip === true, roundTrip ? 'Acme, Inc' : 'FAIL'],
      ['CSV serialize 引号转义', escCsv === '"a,b","c""d"', escCsv],
      ['文本分列 x;y;z → 3 列', t2c === 'x,y,z', t2c],
      ['删除重复 a,a,b,a → 删 2 保 a,b', el._m26removed === 2 && dedup[0] === 'a' && dedup[1] === 'b' && dedup[2] === null, 'removed=' + el._m26removed],
      ['合并计算 sum → 15,27', consol[0] === 15 && consol[1] === 27, consol.join(',')],
      ['数据工具可撤销（undo 后复原）', (() => { el.undo(); const back = ws.getValue(4, 8); el.redo(); return back === null })(), 'undo/redo ok'],
    ]
  },
}
