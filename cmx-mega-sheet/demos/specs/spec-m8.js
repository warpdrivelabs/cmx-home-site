/* M8 · 函数扩容 45→128 + 命名区域 + 整列引用 + 数组字面量 —— 断言同源 verify-m8.mjs */
window.__SPEC__ = {
  id: 'M8',
  title: '函数扩容 + 命名区域 + 数组/整列',
  sub: '内置函数 45→128 · VLOOKUP/SUMIFS/MEDIAN/TEXTJOIN/SWITCH · 命名区域 · A:A 整列 · {1,2;3,4} 数组',
  tags: ['functions×128', 'definedNames', 'whole-col', 'array-literal'],
  features: [
    '<b>函数扩容 45→128</b>：数学/统计/多条件聚合/文本/逻辑/日期/查找引用全族',
    '<b>查找引用</b>：<code>VLOOKUP</code>/<code>HLOOKUP</code>/<code>INDEX</code>/<code>MATCH</code>/<code>XLOOKUP</code>/<code>CHOOSE</code>',
    '<b>多条件聚合</b>：<code>SUMIFS</code>/<code>COUNTIFS</code>/<code>AVERAGEIFS</code>/<code>MAXIFS</code>（通配符 <code>* ?</code>）',
    '<b>命名区域</b>：<code>defineName("SALES","A1:A5")</code> → <code>=SUM(SALES)</code>，随快照往返',
    '<b>整列/整行引用</b>：<code>=SUM(A:A)</code> 钳到 sheet 维度（不遍历百万格）',
    '<b>数组字面量</b>：<code>=SUM({1,2;3,4})</code>=10、<code>=VLOOKUP(2,{1,"a";2,"b"},2,FALSE)</code>',
  ],
  setup (M, el, log) {
    el.loadWorkbook((wb) => {
      wb.clearSheets()
      const s = new M.Worksheet('M8 · 函数', { rowCount: 20, colCount: 6, styleSheet: wb.styleSheet })
      s.setColumnWidth(0, 90); s.setColumnWidth(2, 150); s.setColumnWidth(3, 130)
      s.getCell(0, 0).value(10); s.getCell(1, 0).value(20); s.getCell(2, 0).value(30)
      s.getCell(3, 0).value(40); s.getCell(4, 0).value(50) // A1:A5
      s.getCell(0, 1).value('x'); s.getCell(1, 1).value('y'); s.getCell(2, 1).value('x')
      s.getCell(3, 1).value('y'); s.getCell(4, 1).value('x') // B1:B5
      s.getCell(0, 2).value('SUM(SALES)').style({ bold: true }); s.getCell(0, 3).formula('=SUM(SALES)')
      s.getCell(1, 2).value('SUMIFS x'); s.getCell(1, 3).formula('=SUMIFS(A1:A5, B1:B5, "x")')
      s.getCell(2, 2).value('整列 SUM(A:A)'); s.getCell(2, 3).formula('=SUM(A:A)')
      s.getCell(3, 2).value('VLOOKUP 40'); s.getCell(3, 3).formula('=VLOOKUP(40, A1:B5, 2, FALSE)')
      s.getCell(4, 2).value('RANK 30'); s.getCell(4, 3).formula('=RANK(30, A1:A5)')
      wb.appendSheet(s)
    })
    el.defineName('SALES', 'A1:A5')
    el.recalc()
    log('铺 A1:A5 + 命名区域 SALES')
  },
  checks (M, el) {
    const E = (f) => el.evaluateFormula(f)
    const ws = el.getActiveSheetObject()
    // 先快照落格值（改 A2 会牵动 A:A/RANK/SALES）
    const namedBefore = ws.getValue(0, 3)   // SUM(SALES) → 150
    const sumifsCell = ws.getValue(1, 3)     // SUMIFS → 90
    const wholeCol = ws.getValue(2, 3)       // SUM(A:A) → 150
    const vlookupCell = ws.getValue(3, 3)    // VLOOKUP → y
    const rankCell = ws.getValue(4, 3)       // RANK(30) → 3
    const jsonHasNames = JSON.stringify(el.getWorkbookJson()).includes('SALES')
    // 改源 → 命名聚合跟随
    ws.setValue(1, 0, 200) // A2: 20→200 → SUM(SALES) 150→330
    el.recalc()
    const namedAfter = el.getActiveSheetObject().getValue(0, 3)
    return [
      ['VLOOKUP 数组表 → b', E('=VLOOKUP(2, {1,"a";2,"b";3,"c"}, 2, FALSE)') === 'b', E('=VLOOKUP(2, {1,"a";2,"b";3,"c"}, 2, FALSE)')],
      ['SUMIFS 数组 → 40', E('=SUMIFS({10,20,30}, {"x","y","x"}, "x")') === 40, E('=SUMIFS({10,20,30}, {"x","y","x"}, "x")')],
      ['MEDIAN(1,2,3,4) → 2.5', E('=MEDIAN(1,2,3,4)') === 2.5, E('=MEDIAN(1,2,3,4)')],
      ['TEXTJOIN 跳空 → a-b', E('=TEXTJOIN("-", TRUE, "a", "", "b")') === 'a-b', E('=TEXTJOIN("-", TRUE, "a", "", "b")')],
      ['SWITCH → two', E('=SWITCH(2, 1, "one", 2, "two", "def")') === 'two', E('=SWITCH(2, 1, "one", 2, "two", "def")')],
      ['SUMPRODUCT → 32', E('=SUMPRODUCT({1,2,3}, {4,5,6})') === 32, E('=SUMPRODUCT({1,2,3}, {4,5,6})')],
      ['REPT("ab",3) → ababab', E('=REPT("ab", 3)') === 'ababab', E('=REPT("ab", 3)')],
      ['数组 SUM({1,2;3,4}) → 10', E('=SUM({1,2;3,4})') === 10, E('=SUM({1,2;3,4})')],
      ['YEAR(DATE(2024,3,15)) → 2024', E('=YEAR(DATE(2024,3,15))') === 2024, E('=YEAR(DATE(2024,3,15))')],
      ['EOMONTH 闰年 2 月末', E('=EOMONTH(DATE(2024,2,10),0)') === E('=DATE(2024,2,29)'), 'feb29'],
      ['命名 SUM(SALES) → 150', namedBefore === 150, namedBefore],
      ['SUMIFS 落格 → 90', sumifsCell === 90, sumifsCell],
      ['整列 SUM(A:A) → 150', wholeCol === 150, wholeCol],
      ['VLOOKUP 落格 → y', vlookupCell === 'y', vlookupCell],
      ['RANK(30) → 3', rankCell === 3, rankCell],
      ['命名区域进 JSON', jsonHasNames, 'true'],
      ['改源 → 命名聚合跟随 330', namedAfter === 330, namedAfter],
    ]
  },
}
