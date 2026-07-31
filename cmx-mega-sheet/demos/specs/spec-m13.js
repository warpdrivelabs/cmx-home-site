/* M13 · 富文本 + 条件格式 —— 断言同源 verify-m13.mjs */
window.__SPEC__ = {
  id: 'M13',
  title: '富文本 + 条件格式',
  sub: '格内混合字体/色 · 条件格式渲染时叠加（值规则/色阶/数据条/图标集）不改数据',
  tags: ['richText', 'condFormat', 'colorScale', 'dataBar', 'iconSet'],
  features: [
    '<b>富文本</b>：<code>CellData.rich</code> 与标量 value 并存（不破坏现有格）；逐 run 分段绘制混合字体/色',
    '<b>setRichText</b> 同步 value = 拼接纯文本（供公式/查找/排序/TSV 兜底）',
    '<b>条件格式</b> <code>evaluateRules</code>：渲染前算一次叠加，<b>永不改数据</b>',
    '<b>cellValue</b>：gt/lt/between/contains/top/bottom/duplicate/unique 命中套 style',
    '<b>colorScale</b> 2/3 色线性插值 · <b>dataBar</b> 半透明比例条 · <b>iconSet</b> 箭头/信号灯/评级三分位',
    '<b>随快照往返</b>：<code>conditionalRules</code> + <code>CellSnapshot.rich</code> 不降级',
  ],
  setup (M, el, log) {
    el.loadWorkbook((wb) => {
      wb.clearSheets()
      const s = new M.Worksheet('M13 · 富文本/CF', { rowCount: 15, colCount: 8, styleSheet: wb.styleSheet })
      s.setColumnWidth(0, 170); s.setColumnWidth(1, 90); s.setColumnWidth(2, 100); s.setColumnWidth(3, 100); s.setColumnWidth(4, 90)
      s.getCell(0, 0).value('富文本 →')
      s.getCell(0, 1).value('值规则').style({ bold: true }); s.getCell(0, 2).value('色阶').style({ bold: true })
      s.getCell(0, 3).value('数据条').style({ bold: true }); s.getCell(0, 4).value('图标集').style({ bold: true })
      const vals = [10, 25, 40, 55, 70]
      for (let i = 0; i < 5; i++) {
        s.getCell(i + 1, 1).value(vals[i]); s.getCell(i + 1, 2).value(vals[i])
        s.getCell(i + 1, 3).value(vals[i]); s.getCell(i + 1, 4).value(vals[i])
      }
      wb.appendSheet(s)
    })
    // 富文本 A1
    el.setRichText(0, 0, { runs: [
      { text: '重要', font: { bold: true, foreColor: '#d13438' } },
      { text: '：普通', font: {} },
      { text: '斜体蓝', font: { italic: true, foreColor: '#0563c1' } },
    ] })
    // 条件格式 4 列
    el.addConditionalRule({ range: { row: 1, col: 1, rowCount: 5, colCount: 1 }, type: 'cellValue', operator: 'gt', value1: 30, style: { backColor: '#ffc7ce', foreColor: '#9c0006' } })
    el.addConditionalRule({ range: { row: 1, col: 2, rowCount: 5, colCount: 1 }, type: 'colorScale', colors: ['#f8696b', '#ffeb84', '#63be7b'] })
    el.addConditionalRule({ range: { row: 1, col: 3, rowCount: 5, colCount: 1 }, type: 'dataBar', barColor: '#638ec6' })
    el.addConditionalRule({ range: { row: 1, col: 4, rowCount: 5, colCount: 1 }, type: 'iconSet', iconSet: 'arrows' })
    log('富文本 3 runs + 4 条 CF 规则')
  },
  checks (M, el) {
    const ws = el.getActiveSheetObject()
    const overlays = M.evaluateRules(ws, el.listConditionalRules())
    return [
      ['富文本拼纯文本', ws.getValue(0, 0) === '重要：普通斜体蓝', ws.getValue(0, 0)],
      ['富文本 3 runs', ws.getRichText(0, 0)?.runs.length === 3, ws.getRichText(0, 0)?.runs.length],
      ['CF 规则数 = 4', el.listConditionalRules().length === 4, el.listConditionalRules().length],
      ['cellValue 命中 (70>30)', !!overlays.get('4,1')?.style, 'hit'],
      ['cellValue 不命中 (10<30)', !overlays.get('1,1')?.style, 'miss'],
      ['colorScale 最小值红', overlays.get('1,2')?.fill === '#f8696b', overlays.get('1,2')?.fill],
      ['colorScale 最大值绿', overlays.get('5,2')?.fill === '#63be7b', overlays.get('5,2')?.fill],
      ['dataBar 比例 1.0', Math.abs((overlays.get('5,3')?.bar?.ratio ?? 0) - 1) < 0.01, overlays.get('5,3')?.bar?.ratio],
      ['iconSet 高档 index=2', overlays.get('5,4')?.icon?.index === 2, overlays.get('5,4')?.icon?.index],
      ['CF 不改数据（值仍 70）', ws.getValue(5, 1) === 70, ws.getValue(5, 1)],
    ]
  },
}
