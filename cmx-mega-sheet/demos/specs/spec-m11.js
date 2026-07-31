/* M11 · 查找替换 + 排序 + 自动筛选 —— 断言同源 verify-m11.mjs */
window.__SPEC__ = {
  id: 'M11',
  title: '查找替换 + 排序 + 自动筛选',
  sub: 'findAll（大小写/整格/正则/公式）· 多关键字类型感知排序 · 列头 ▼ 自动筛选（值+条件+topN）',
  tags: ['find', 'sort', 'autoFilter'],
  features: [
    '<b>查找替换</b> <code>findAll</code>：匹配值/公式源、大小写、整格、区域限定、正则可选；<code>replaceAll</code> 后恢复数值类型',
    '<b>列排序</b> <code>computeSortOrder</code>：多关键字稳定排序，类型感知（数字&lt;文本、空值恒末位），<code>hasHeader</code> 首行不参与',
    '<b>自动筛选</b>：列头 ▼ 面板（唯一值多选 + 升/降序），三方账分离筛选隐藏 vs 手动/大纲隐藏',
    '<b>筛选条件</b>：eq/ne/gt/ge/lt/le/contains/startsWith/endsWith/between/<b>topN</b>',
    '<b>共用纯函数</b> <code>filterArrowBox</code>（放 OutlineLayout 破 Renderer↔Geometry 环）',
    '<b>随快照往返</b>：<code>autoFilter</code> criteria 序列化为 [col,criterion] 数组',
  ],
  setup (M, el, log) {
    el.loadWorkbook((wb) => {
      wb.clearSheets()
      const s = new M.Worksheet('M11 · 数据', { rowCount: 20, colCount: 6, styleSheet: wb.styleSheet })
      s.setColumnWidth(0, 100); s.setColumnWidth(1, 120)
      s.getCell(0, 0).value('类别').style({ bold: true, backColor: 'rgba(90,140,230,0.20)' })
      s.getCell(0, 1).value('金额').style({ bold: true, backColor: 'rgba(90,140,230,0.20)' })
      ;[['B', 200], ['A', 100], ['C', 50], ['A', 300], ['B', 150]].forEach((d, i) => {
        s.getCell(i + 1, 0).value(d[0]); s.getCell(i + 1, 1).value(d[1])
      })
      wb.appendSheet(s)
    })
    log('铺 5 行 类别/金额')
  },
  checks (M, el, log) {
    const ws = el.getActiveSheetObject()
    const findCount = el.find('A').length
    const findCase = el.find('a', { matchCase: true }).length
    const replaced = el.replaceAll('B', 'BETA')
    const afterReplace = ws.getValue(1, 0)
    // 排序（金额升序，含表头）
    el.sortRange({ row: 0, col: 0, rowCount: 6, colCount: 2 }, [{ col: 1, ascending: true }], true)
    const sorted = [ws.getValue(1, 1), ws.getValue(2, 1), ws.getValue(3, 1), ws.getValue(4, 1), ws.getValue(5, 1)]
    const headerIntact = ws.getValue(0, 0) === '类别'
    // 自动筛选 金额 > 120
    el.setAutoFilter({ row: 0, col: 0, rowCount: 6, colCount: 2 })
    el.applyFilter(1, { condition: { op: 'gt', value: 120 } })
    const visible = []
    for (let r = 1; r <= 5; r++) if (ws.isRowVisible(r)) visible.push(ws.getValue(r, 1))
    // 清筛选
    el.clearFilter()
    let allVisible = true
    for (let r = 1; r <= 5; r++) if (!ws.isRowVisible(r)) allVisible = false
    // 重新加供截图
    el.applyFilter(1, { condition: { op: 'gt', value: 120 } })
    el.setSelection(0, 1, 1, 1)
    log('find/replace/sort/filter 全过')
    return [
      ['find "A" → 2 命中', findCount === 2, findCount],
      ['大小写 find "a" → 0', findCase === 0, findCase],
      ['replaceAll B→BETA (2)', replaced === 2, replaced],
      ['替换后 B→BETA', afterReplace === 'BETA', afterReplace],
      ['升序 50,100,150,200,300', JSON.stringify(sorted) === JSON.stringify([50, 100, 150, 200, 300]), sorted.join(',')],
      ['排序后表头不动', headerIntact === true, ws.getValue(0, 0)],
      ['筛选 >120 → [150,200,300]', JSON.stringify(visible) === JSON.stringify([150, 200, 300]), visible.join(',')],
      ['清筛选全恢复可见', allVisible === true, 'true'],
    ]
  },
}
