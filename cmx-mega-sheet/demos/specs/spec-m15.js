/* M15 · 打印 + 手写 PDF/HTML 导出 —— 断言同源 verify-m15.mjs */
window.__SPEC__ = {
  id: 'M15',
  title: '打印 + PDF/HTML 导出',
  sub: '页面设置 + 分页 · HTML 导出（带条件格式底色）· 零依赖手写 PDF（真浏览器解析）',
  tags: ['paginate', 'exportHtml', 'pdf'],
  features: [
    '<b>页面设置 + 分页</b> <code>paginate</code>：纸张(A4/A3/Letter/Legal)扣边距→可打印区，fitToPages 自动缩放，printTitles 每页重复行列',
    '<b>HTML 导出</b>：<code>&lt;table&gt;</code>+colgroup+内联样式+合并 rowspan/colspan + <b>M13 条件格式底色叠加</b>',
    '<b>零依赖手写 PDF</b>（clean-room，同 zip/inflate）：<code>PdfPage</code> 绘图 API + <code>buildPdf</code>（Catalog/Pages/Font/xref/trailer）',
    '<b>真浏览器解析</b>：手写 PDF 头 <code>%PDF</code> 尾 <code>%%EOF</code>，Chrome 内置 PDF 查看器可渲染',
    '<b>页眉页脚宏</b>：<code>&amp;P/&amp;N</code> 页码/总页',
    '<b>element 门面</b>：<code>setPageSetup/exportHtml/exportPdf/getPageCount/print</code>',
  ],
  setup (M, el, log) {
    el.loadWorkbook((wb) => {
      wb.clearSheets()
      const s = new M.Worksheet('M15 · 打印', { rowCount: 60, colCount: 12, styleSheet: wb.styleSheet })
      s.getCell(0, 0).value('季度报表').style({ bold: true, backColor: '#dce6f1' })
      const hdr = ['项目', 'Q1', 'Q2', 'Q3', 'Q4']
      for (let c = 0; c < hdr.length; c++) s.getCell(1, c).value(hdr[c]).style({ bold: true, backColor: '#f0f0f0' })
      for (let rr = 2; rr < 40; rr++) {
        s.getCell(rr, 0).value('行' + (rr - 1))
        for (let c = 1; c < 5; c++) s.getCell(rr, c).value(rr * 10 + c)
      }
      s.addConditionalRule({ range: { row: 2, col: 1, rowCount: 38, colCount: 4 }, type: 'cellValue', operator: 'gt', value1: 300, style: { backColor: '#ffc7ce' } })
      wb.appendSheet(s)
    })
    el.setPageSetup({ orientation: 'landscape', paperSize: 'A4', printTitles: { rowStart: 1, rowEnd: 1 }, header: '季度报表 &P/&N' })
    el.setPrintArea({ row: 0, col: 0, rowCount: 40, colCount: 5 })
    log('设 A4 横向 + 重复标题行 + 打印区 40×5')
  },
  checks (M, el, log) {
    const pc = el.getPageCount()
    const html = el.exportHtml()
    const pdf = el.exportPdf()
    const head = String.fromCharCode(...pdf.slice(0, 8))
    const tail = String.fromCharCode(...pdf.slice(-8))
    log('分页 ' + pc.total + ' 页 · HTML ' + html.length + 'B · PDF ' + pdf.length + 'B')
    return [
      ['分页多页 (total>1)', pc.total > 1, pc.total + ' 页'],
      ['HTML 完整文档', html.includes('<!DOCTYPE html>'), 'doctype'],
      ['HTML 带条件格式底色', html.includes('background-color:#ffc7ce'), '#ffc7ce'],
      ['HTML 带数据', html.includes('季度报表'), 'ok'],
      ['PDF 头 %PDF', head.startsWith('%PDF'), head.slice(0, 4)],
      ['PDF 尾 %%EOF', tail.includes('EOF'), 'EOF'],
      ['PDF 非平凡大小', pdf.length > 500, pdf.length + 'B'],
    ]
  },
}
