/* M7 · 数字格式串引擎 + 日期序列子系统 —— 断言同源 verify-m7.mjs */
window.__SPEC__ = {
  id: 'M7',
  title: '数字格式串引擎 + 日期序列',
  sub: 'Excel 格式串编译/执行 · 颜色段 · 日期掩码 · 1900 序列（含闰年 bug 兼容）',
  tags: ['numFmt/compile', 'numFmt/apply', 'dateSerial'],
  features: [
    '真正的 <b>Excel 格式串引擎</b>：<code>#,##0.00</code> 千分位、<code>0.00%</code> 百分、<code>#,##0;(#,##0)</code> 括号负数',
    '<b>颜色段</b> <code>[Red]</code>：负数红字由格式串决定（非硬编码），真 canvas 上像素级红字',
    '<b>缩放/科学/分数</b>：尾逗号 <code>#,##0,"K"</code> ÷1000、<code>0.00E+00</code>、<code># ?/?</code>',
    '<b>条件段</b> <code>[&gt;=100]"大";[&lt;0]"负";0</code>：无数字占位段只出字面量',
    '<b>日期掩码</b>：<code>yyyy-mm-dd</code> / <code>yyyy年m月d日</code> / <code>mmm d, yyyy</code> / <code>h:mm AM/PM</code>',
    '<b>单一事实源</b>：<code>TEXT()</code> 函数删平行实现，复用同一 <code>formatWith</code>',
  ],
  setup (M, el) {
    el.loadWorkbook((wb) => {
      wb.clearSheets()
      const s = new M.Worksheet('M7 · 数字格式', { rowCount: 16, colCount: 5, styleSheet: wb.styleSheet })
      s.setColumnWidth(0, 130); s.setColumnWidth(1, 150); s.setColumnWidth(2, 180)
      s.getCell(0, 0).value('类别').style({ bold: true, backColor: 'rgba(90,140,230,0.18)' })
      s.getCell(0, 1).value('值').style({ bold: true, backColor: 'rgba(90,140,230,0.18)' })
      s.getCell(0, 2).value('格式串').style({ bold: true, backColor: 'rgba(90,140,230,0.18)' })
      const rows = [
        ['正数千分位', 1234.5, '#,##0.00;[Red](#,##0.00)'],
        ['负数(红字)', -1234.5, '#,##0.00;[Red](#,##0.00)'],
        ['百分比', 0.1234, '0.00%'],
        ['缩放 K', 12000, '#,##0,"K"'],
        ['科学计数', 0.00005, '0.00E+00'],
        ['分数', 1.25, '# ?/?'],
        ['日期', M.dateToSerial(2024, 1, 15), 'yyyy-mm-dd'],
        ['中式日期', M.dateToSerial(2024, 1, 15), 'yyyy年m月d日'],
        ['英文日期', M.dateToSerial(2024, 1, 15), 'mmm d, yyyy'],
        ['时间', M.partsToSerial(2024, 6, 15, 13, 45, 30), 'h:mm AM/PM'],
      ]
      rows.forEach(([label, val, fmt], i) => {
        const r = i + 1
        s.getCell(r, 0).value(label)
        s.getCell(r, 1).value(val).style({ formatter: fmt, hAlign: 'right' })
        s.getCell(r, 2).value(fmt).style({ foreColor: '#7a8296' })
      })
      wb.appendSheet(s)
    })
    el.setSelection(2, 1, 1, 1) // 高亮负数红字格
  },
  checks (M, el) {
    const F = (v, f) => M.formatCell(v, f)
    const s1 = M.dateToSerial(2024, 1, 15)
    const s2 = M.partsToSerial(2024, 6, 15, 13, 45, 30)

    // 渲染层：读负数格真 canvas 像素确认红字
    let negRed = 0
    const rect = el.getCellRect(2, 1, 1, 1)
    const canvas = el.shadowRoot ? el.shadowRoot.querySelector('canvas') : el.querySelector('canvas')
    if (canvas && rect) {
      const dpr = window.devicePixelRatio || 1
      const px = canvas.getContext('2d').getImageData(rect.x * dpr, rect.y * dpr,
        Math.max(1, rect.width * dpr), Math.max(1, rect.height * dpr)).data
      for (let i = 0; i < px.length; i += 4) if (px[i + 3] > 40 && px[i] > 150 && px[i + 1] < 90 && px[i + 2] < 90) negRed++
    }

    return [
      ['千分位 → 1,234.50', F(1234.5, '#,##0.00').text === '1,234.50', F(1234.5, '#,##0.00').text],
      ['百分比 → 12.34%', F(0.1234, '0.00%').text === '12.34%', F(0.1234, '0.00%').text],
      ['括号负数 → (1,234)', F(-1234, '#,##0;(#,##0)').text === '(1,234)', F(-1234, '#,##0;(#,##0)').text],
      ['[Red] 负数色 = #ff0000', F(-1234, '#,##0.00;[Red](#,##0.00)').color === '#ff0000', F(-1234, '#,##0.00;[Red](#,##0.00)').color],
      ['正数无颜色段', (F(1234, '#,##0.00;[Red](#,##0.00)').color ?? null) === null, 'null'],
      ['缩放 ÷1000+"K" → 12K', F(12000, '#,##0,"K"').text === '12K', F(12000, '#,##0,"K"').text],
      ['科学 → 5.00E-01', F(0.5, '0.00E+00').text === '5.00E-01', F(0.5, '0.00E+00').text],
      ['分数 → 1 1/4', F(1.25, '# ?/?').text === '1 1/4', F(1.25, '# ?/?').text],
      ['条件段 150 → 大', F(150, '[>=100]"大";[<0]"负";0').text === '大', F(150, '[>=100]"大";[<0]"负";0').text],
      ['条件段 -5 → 负', F(-5, '[>=100]"大";[<0]"负";0').text === '负', F(-5, '[>=100]"大";[<0]"负";0').text],
      ['日期 → 2024-01-15', F(s1, 'yyyy-mm-dd').text === '2024-01-15', F(s1, 'yyyy-mm-dd').text],
      ['中式 → 2024年1月15日', F(s1, 'yyyy年m月d日').text === '2024年1月15日', F(s1, 'yyyy年m月d日').text],
      ['英文 → Jan 15, 2024', F(s1, 'mmm d, yyyy').text === 'Jan 15, 2024', F(s1, 'mmm d, yyyy').text],
      ['时间 → 1:45 PM', F(s2, 'h:mm AM/PM').text === '1:45 PM', F(s2, 'h:mm AM/PM').text],
      ['TEXT() 复用引擎 → -1,234.50', el.evaluateFormula('=TEXT(-1234.5,"#,##0.00")') === '-1,234.50', el.evaluateFormula('=TEXT(-1234.5,"#,##0.00")')],
      ['负数在真 canvas 上渲染为红字', negRed > 0, negRed + 'px'],
    ]
  },
}
