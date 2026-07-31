/* M16 · XLSX 全保真 + DEFLATE 压缩 + 增量重算 —— 断言同源 verify-m16.mjs（收口里程碑） */
window.__SPEC__ = {
  id: 'M16',
  title: 'XLSX 全保真 + DEFLATE + 增量重算',
  sub: '收口里程碑 · 零依赖 DEFLATE 压缩写 · 增量重算 · 冻结/筛选/验证/页面设置全保真往返（openpyxl 互通）',
  tags: ['deflate', 'recalcCells', 'xlsx-fidelity'],
  features: [
    '<b>零依赖 DEFLATE 压缩写</b>（配对既有 inflate）：LZ77 哈希链 + 固定 Huffman；三向互通（node zlib/openpyxl 读我方压缩）',
    '<b>增量重算</b> <code>recalcCells(seeds)</code>：图增量维护 + <code>affectedBy</code> 闭包 + volatile 集，只重算子集；大表编辑 O(全簿)→O(受影响)',
    '<b>XLSX 全保真</b>：<code>&lt;pane&gt;</code>(冻结) + <code>&lt;autoFilter&gt;</code> + <code>&lt;dataValidations&gt;</code> + <code>&lt;pageSetup&gt;</code> 读写',
    '<b>element 往返</b>：<code>exportXlsx</code> 经 snapshot 带视口冻结、<code>importXlsx</code> 复原',
    '<b>工业工具互通</b>：openpyxl 读 <code>frozen=B2|autofilter|dvcount|orient=landscape</code>',
    '<b>v2 路线收口</b>：P0+M7–M16 全部落地，自研引擎成功能完整通用电子表格',
  ],
  setup (M, el, log) {
    el.loadWorkbook((wb) => {
      wb.clearSheets()
      const s = new M.Worksheet('M16 · 收口', { rowCount: 100, colCount: 15, styleSheet: wb.styleSheet })
      s.getCell(0, 0).value('Item'); s.getCell(0, 1).value('Q1'); s.getCell(0, 2).value('Total')
      for (let rr = 1; rr < 60; rr++) {
        s.getCell(rr, 0).value('R' + rr)
        s.getCell(rr, 1).value(rr * 10)
        s.getCell(rr, 2).formula('=B' + (rr + 1) + '*2')
      }
      wb.appendSheet(s)
    })
    const ws = el.getActiveSheetObject()
    // 增量重算：改 B2 → C2 增量跟随
    ws.setValue(1, 1, 500)
    el.recalcCells([{ row: 1, col: 1 }])
    // 全保真态
    el.freezePanes(1, 1)
    el.setAutoFilter({ row: 0, col: 0, rowCount: 60, colCount: 3 })
    el.setDataValidation({ range: { row: 1, col: 3, rowCount: 10, colCount: 1 }, type: 'list', list: ['低', '中', '高'] })
    el.setPageSetup({ orientation: 'landscape', paperSize: 'A4', scale: 90 })
    log('增量改 B2=500 · 冻结+筛选+验证+页面设置')
  },
  async checks (M, el, log) {
    const ws = el.getActiveSheetObject()
    const incrC2 = ws.getValue(1, 2) // 500*2 = 1000（增量路径）
    // 导出 DEFLATE 压缩 XLSX
    const xlsx = el.exportXlsx()
    // 我方 re-import 往返：全保真态复原
    el.importXlsx(xlsx)
    await new Promise(r => setTimeout(r, 40))
    const ws2 = el.getActiveSheetObject()
    const reFreeze = el.getFrozenRowCount() + '/' + el.getFrozenColumnCount()
    const reFilter = !!ws2.autoFilter
    const reValidation = ws2.getValidationAt(1, 3)?.type
    const ps = ws2.getPageSetup()
    // DEFLATE 往返对拍
    const src = new TextEncoder().encode('<c r="A1"><v>1</v></c>'.repeat(80))
    const back = M.inflateRaw(M.deflateRaw(src), src.length)
    const deflateOk = back.length === src.length && back.every((b, i) => b === src[i])
    const compressed = M.deflateRaw(src).length < src.length
    log('re-import 冻结 ' + reFreeze + ' · DEFLATE ' + M.deflateRaw(src).length + '/' + src.length + 'B')
    return [
      ['增量重算 C2 = 1000', incrC2 === 1000, incrC2],
      ['DEFLATE 往返一致', deflateOk === true, 'ok'],
      ['DEFLATE 确实压缩', compressed === true, M.deflateRaw(src).length + '<' + src.length],
      ['XLSX 导出非平凡', xlsx.length > 500, xlsx.length + 'B'],
      ['re-import 冻结 1/1', reFreeze === '1/1', reFreeze],
      ['re-import 自动筛选', reFilter === true, 'true'],
      ['re-import list 验证', reValidation === 'list', reValidation],
      ['re-import 页面横向/A4', ps?.orientation === 'landscape' && ps?.paperSize === 'A4', ps?.orientation + ',' + ps?.paperSize],
    ]
  },
}
