/* M12 · 单元格类型 + 数据验证 —— 断言同源 verify-m12.mjs */
window.__SPEC__ = {
  id: 'M12',
  title: '单元格类型 + 数据验证',
  sub: 'list 下拉 · whole/decimal/date/textLength 校验 · 超链接 · 复选框（提交前校验，失败拒写+气泡）',
  tags: ['validation', 'cellType', 'hyperlink', 'checkbox'],
  features: [
    '<b>数据验证</b> <code>validateValue</code>：list/whole/decimal/date/textLength/custom + operator（between/eq/gt…）',
    '<b>提交前校验</b>：commitEdit 失败拒绝写入 + <code>onValidationError</code> 弹气泡（公式不校验）',
    '<b>单元格类型分派</b>：list 验证 → <code>&lt;select&gt;</code> 下拉 overlay（选择即提交）',
    '<b>复选框</b> <code>cellType=checkbox</code>：画方框+勾，点击切 bool（可撤销，类型不进数据保纯净）',
    '<b>超链接</b>：蓝色下划线字，点击派 <code>cmx-hyperlink</code>（宿主可 preventDefault）',
    '<b>随快照往返</b>：<code>validations</code> + <code>hyperlinks</code>',
  ],
  setup (M, el, log) {
    el.loadWorkbook((wb) => {
      wb.clearSheets()
      const s = new M.Worksheet('M12 · 类型', { rowCount: 15, colCount: 6, styleSheet: wb.styleSheet })
      s.setColumnWidth(0, 110); s.setColumnWidth(1, 140); s.setColumnWidth(2, 90); s.setColumnWidth(3, 110)
      s.getCell(0, 0).value('等级').style({ bold: true }); s.getCell(0, 1).value('链接').style({ bold: true })
      s.getCell(0, 2).value('完成').style({ bold: true }); s.getCell(0, 3).value('分数(1-100)').style({ bold: true })
      s.getCell(1, 0).value('中'); s.getCell(1, 1).value('cmx.dev'); s.getCell(1, 2).value(false); s.getCell(1, 3).value(50)
      wb.appendSheet(s)
    })
    // list 验证
    el.setDataValidation({ range: { row: 1, col: 0, rowCount: 5, colCount: 1 }, type: 'list', list: ['低', '中', '高'] })
    // whole 验证（1-100）
    el.setDataValidation({ range: { row: 1, col: 3, rowCount: 5, colCount: 1 }, type: 'whole', operator: 'between', formula1: 1, formula2: 100, error: '须在1-100' })
    // 超链接
    el.setHyperlink(1, 1, { url: 'https://cmx.dev' })
    // 复选框
    el.setCheckbox({ row: 1, col: 2, rowCount: 3, colCount: 1 }, true)
    el.setSelection(1, 0, 1, 1)
    log('设 list 验证 + whole 验证 + 超链接 + 复选框')
  },
  checks (M, el) {
    const ws = el.getActiveSheetObject()
    const listV = el.getDataValidation(1, 0)
    const wholeV = el.getDataValidation(1, 3)
    return [
      ['list 验证已设', listV?.type === 'list', listV?.type],
      ['list 三选项 低/中/高', JSON.stringify(listV?.list) === JSON.stringify(['低', '中', '高']), (listV?.list || []).join('/')],
      ['whole 验证拒 999', M.validateValue(wholeV, '999').ok === false, 'reject'],
      ['whole 验证收 50', M.validateValue(wholeV, '50').ok === true, 'accept'],
      ['textLength 语义（validateValue）', M.validateValue({ type: 'textLength', operator: 'le', formula1: 3 }, 'abcd').ok === false, 'len>3 reject'],
      ['超链接已设', el.getHyperlink(1, 1)?.url === 'https://cmx.dev', el.getHyperlink(1, 1)?.url],
      ['复选框 cellType', ws.getStyle(1, 2)?.cellType === 'checkbox', ws.getStyle(1, 2)?.cellType],
      ['复选框初值 false', ws.getValue(1, 2) === false, String(ws.getValue(1, 2))],
      ['验证随快照往返', (() => { const snap = el.toSnapshot(); el.fromSnapshot(snap); return el.getDataValidation(1, 0)?.type === 'list' })(), 'ok'],
    ]
  },
}
