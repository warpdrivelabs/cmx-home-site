/* M10 · 编辑体验：剪贴板/填充/键盘/右键/格式刷 —— 断言同源 verify-m10.mjs */
window.__SPEC__ = {
  id: 'M10',
  title: '编辑体验 · 剪贴板/填充/键盘/右键/格式刷',
  sub: '系统剪贴板 TSV/HTML · 自动填充手柄（等差/星期/公式平移）· 键盘导航 · 右键菜单 · autoFit · 格式刷',
  tags: ['FillEngine', 'Clipboard', 'context-menu', 'format-painter'],
  features: [
    '<b>系统剪贴板互通</b>：copy/cut 写 <code>clipboardData</code> TSV+HTML；paste 优先内部剪贴板（含公式平移）',
    '<b>自动填充手柄</b> <code>inferFill</code>：数字等差、星期/月份循环、前缀+尾数、公式引用平移',
    '<b>键盘导航补全</b>：Ctrl+方向跳数据边界、Enter/Tab 选区内回绕、Home/End、PageUp/Down、Shift/Ctrl+Space',
    '<b>右键上下文菜单</b>：剪切/复制/粘贴/插删行列/合并/清除，共 10 项，随 light/dark',
    '<b>格式刷</b>：<code>copyFormat</code>/<code>pasteFormat</code> 只搬样式不搬值（可撤销）',
    '<b>autoFit</b>：双击列/行头边界，真 <code>measureText</code> 量测最宽内容',
  ],
  setup (M, el, log) {
    el.loadWorkbook((wb) => {
      wb.clearSheets()
      const s = new M.Worksheet('M10 · 编辑', { rowCount: 20, colCount: 10, styleSheet: wb.styleSheet })
      s.setColumnWidth(4, 90)
      s.getCell(0, 0).value(1); s.getCell(1, 0).value(2) // A1:A2 供数字填充
      s.getCell(0, 2).value('Mon')                       // C1 星期填充
      s.getCell(0, 4).value('这是一段很长的用来测 autoFit 的内容文字')
      s.getCell(0, 6).value('SRC').style({ bold: true, backColor: '#ffe08a' }) // 格式刷源
      wb.appendSheet(s)
    })
    log('铺填充源 A1:A2=1,2 · C1=Mon · 格式刷源 G1')
  },
  checks (M, el) {
    const ws = el.getActiveSheetObject()
    // 数字填充 A1:A2=1,2 → A6
    el.setSelection(0, 0, 2, 1)
    el.fillTo(5, 0)
    const fillNums = [ws.getValue(2, 0), ws.getValue(3, 0), ws.getValue(4, 0), ws.getValue(5, 0)]
    // 星期填充 C1=Mon → C4
    el.setSelection(0, 2, 1, 1)
    el.fillTo(3, 2)
    const fillDays = [ws.getValue(1, 2), ws.getValue(2, 2), ws.getValue(3, 2)]
    // TSV 序列化
    const tsv = M.serializeTSV(ws, new M.Range(0, 0, 2, 1))
    // 格式刷 G1 → A10
    el.setSelection(0, 6, 1, 1); el.copyFormat()
    el.setSelection(9, 0, 1, 1); el.pasteFormat()
    const a10 = ws.getStyle(9, 0)
    const painted = !!(a10 && a10.bold && a10.backColor)
    // autoFit E 列
    const beforeW = ws.getColumnWidth(4)
    el.autoFitColumn(4)
    const afterW = ws.getColumnWidth(4)
    // inferFill 纯函数：公式引用平移
    const shifted = M.inferFill([{ formula: '=B1*2' }], 2, 'down')
    return [
      ['数字等差填充 → 3,4,5,6', JSON.stringify(fillNums) === JSON.stringify([3, 4, 5, 6]), fillNums.join(',')],
      ['星期循环填充 → Tue,Wed,Thu', JSON.stringify(fillDays) === JSON.stringify(['Tue', 'Wed', 'Thu']), fillDays.join(',')],
      ['serializeTSV → "1\\n2"', tsv === '1\n2', JSON.stringify(tsv)],
      ['格式刷搬 粗体+底色', painted === true, 'bold+bg'],
      ['autoFit 列宽增长', afterW > beforeW, beforeW + '→' + afterW],
      ['A6=6（填充落格）', ws.getValue(5, 0) === 6, ws.getValue(5, 0)],
      ['inferFill 公式平移 2 项', Array.isArray(shifted) && shifted.length === 2, shifted.length + ' items'],
    ]
  },
}
