/* M99 · 迷你图 + 多级分组 综合演示 —— 断言同源 verify-m99.mjs
 *
 * 四个 sheet 各演一种场景，页签栏切换：
 *   ① 迷你图        —— 格内 7 型微图（复用 M21）
 *   ② 行·多级分组   —— 行三级嵌套大纲（左侧行大纲带 + 角上 1/2/3 层级开关）
 *   ③ 列·多级分组   —— 列三级嵌套大纲（上方列大纲带 + 角上 1/2/3 层级开关）
 *   ④ 行列·同时分组 —— 双轴各三级嵌套（角上留首格给另一轴垂直排；单轴不留空）
 */
window.__SPEC__ = {
  id: 'M99',
  title: '迷你图 + 多级分组 + 样式 + 图表 综合',
  sub: '六场景各一 sheet：迷你图 / 行多级分组 / 列多级分组 / 行列同时分组 / 字体·背景·边框 / 图表 11 类 —— 页签栏切换',
  tags: ['sparkline', 'outline', 'style', 'border', 'charts'],
  features: [
    '<b>页签栏分场景</b>：六个 sheet 各演一种能力，点底部页签切换',
    '<b>迷你图</b>：line/area/column/winloss/bar/pie/bullet 七型，格内 2px 内缩、柱不溢格',
    '<b>行·多级分组</b>：三级嵌套行大纲（level 0/1/2），左侧大纲带 +/- 折叠、角上 1/2/3 层级总开关',
    '<b>列·多级分组</b>：三级嵌套列大纲，上方大纲带 +/- 折叠',
    '<b>行列同时分组</b>：双轴各三级，角上首格留给另一轴垂直排；<b>单轴不留空首格</b>',
    '<b>字体 / 背景 / 边框</b>：字族·粗斜下删线·字号·旋转 · 8 色背景+前景 · thin/medium/thick/double/dashed/dotted/对角 边框',
    '<b>图表 11 类</b>：column/bar/line/area/pie/doughnut/scatter/bubble/radar/stock/combo，手写零依赖 + 图例/数据标签/趋势线/双轴',
    '<b>全随快照往返</b>：分组折叠态 / 样式 / 图表 <code>getWorkbookJson</code> 后结构保持',
  ],
  setup (M, el, log) {
    el.loadWorkbook((wb) => {
      wb.clearSheets()
      wb.styleSheet.define('title', { bold: true, fontSize: 15, hAlign: 'center' })
      wb.styleSheet.define('hdr', { bold: true, backColor: 'rgba(90,140,230,0.20)', hAlign: 'center' })
      wb.styleSheet.define('money', { formatter: '#,##0.00', hAlign: 'right' })
      wb.styleSheet.define('total', { bold: true, formatter: '#,##0.00', hAlign: 'right', backColor: 'rgba(90,140,230,0.14)' })
      wb.styleSheet.define('sub', { formatter: '#,##0.00', hAlign: 'right', backColor: 'rgba(90,140,230,0.06)' })

      // ── ① 迷你图 ──────────────────────────────
      const sp = new M.Worksheet('① 迷你图', { rowCount: 24, colCount: 12, styleSheet: wb.styleSheet })
      sp.setColumnWidth(0, 90); sp.setColumnWidth(1, 150)
      sp.getCell(0, 0).value('趋势').style({ styleName: 'hdr' })
      sp.getCell(0, 1).value('迷你图').style({ styleName: 'hdr' })
      const trend = [3, 7, 4, 9, 6, 11, 8, 14]
      const winloss = [1, -1, 1, 1, -1, -1, 1, -1]
      trend.forEach((v, i) => sp.getCell(0, 3 + i).value(v))
      winloss.forEach((v, i) => sp.getCell(1, 3 + i).value(v))
      ;[20, 45, 30, 55, 40].forEach((v, i) => sp.getCell(2, 3 + i).value(v)) // column/pie
      sp.getCell(3, 3).value(72) // bullet actual
      ;['折线', '柱', '输赢', 'KPI', '填充', '微饼'].forEach((n, i) => sp.getCell(2 + i, 0).value(n))
      sp.setRowHeight(2, 26); sp.setRowHeight(3, 26); sp.setRowHeight(4, 26)
      sp.setRowHeight(5, 26); sp.setRowHeight(6, 26); sp.setRowHeight(7, 26)
      wb.appendSheet(sp)

      // ── ② 行·多级分组（三级嵌套）─────────────────
      // 汇总在首（summaryBelow=false）→ +/- 按钮在组顶端
      const rg = new M.Worksheet('② 行·多级分组', { rowCount: 30, colCount: 8, styleSheet: wb.styleSheet })
      rg.setColumnWidth(0, 200); rg.setColumnWidth(1, 130); rg.setColumnWidth(2, 130)
      rg.getCell(0, 0).value('区域 / 客户 · 应收明细').style({ styleName: 'title' })
      rg.addSpan(0, 0, 1, 3); rg.setRowHeight(0, 30)
      rg.getCell(1, 0).value('项目').style({ styleName: 'hdr' })
      rg.getCell(1, 1).value('期初').style({ styleName: 'hdr' })
      rg.getCell(1, 2).value('期末').style({ styleName: 'hdr' })
      // 行结构：行2 合计 / 行3 华东小计 / 行4-5 客户 / 行6 华南小计 / 行7-8 客户
      const rows = [
        ['合计', 'total', 8300, 9200],
        ['华东 小计', 'sub', 4300, 4800],
        ['上海A公司', 'money', 2600, 2900],
        ['杭州B公司', 'money', 1700, 1900],
        ['华南 小计', 'sub', 4000, 4400],
        ['广州C公司', 'money', 2100, 2300],
        ['深圳D公司', 'money', 1900, 2100],
      ]
      rows.forEach(([n, st, a, b], i) => {
        const r = 2 + i
        rg.getCell(r, 0).value(n).style(st === 'money' ? {} : { bold: true })
        rg.getCell(r, 1).value(a).style({ styleName: st })
        rg.getCell(r, 2).value(b).style({ styleName: st })
      })
      rg.summaryBelow = false
      rg.rowOutlines.group(2, 7) // level 0：合计[2..8]
      rg.rowOutlines.group(3, 3) // level 1：华东[3..5]（小计3 + 客户4,5）
      rg.rowOutlines.group(6, 3) // level 1：华南[6..8]（小计6 + 客户7,8）
      rg.applyOutlineVisibility()
      wb.appendSheet(rg)

      // ── ③ 列·多级分组（三级嵌套）─────────────────
      // 汇总在左（summaryRight=false）→ +/- 按钮在组左端
      const cg = new M.Worksheet('③ 列·多级分组', { rowCount: 12, colCount: 16, styleSheet: wb.styleSheet })
      cg.setColumnWidth(0, 120)
      cg.getCell(0, 0).value('项目').style({ styleName: 'hdr' })
      // 列结构：B 全年合计 / C 上半年小计 / D,E Q1,Q2 / F 下半年小计 / G,H Q3,Q4
      const colHdr = ['全年合计', '上半年', 'Q1', 'Q2', '下半年', 'Q3', 'Q4']
      colHdr.forEach((h, i) => { cg.setColumnWidth(1 + i, 96); cg.getCell(0, 1 + i).value(h).style({ styleName: 'hdr' }) })
      const dataRows = [
        ['营业收入', [3200, 1570, 750, 820, 1630, 800, 830]],
        ['营业成本', [1980, 960, 460, 500, 1020, 510, 510]],
        ['毛利', [1220, 610, 290, 320, 610, 290, 320]],
      ]
      dataRows.forEach(([name, vals], i) => {
        const r = 1 + i
        cg.getCell(r, 0).value(name).style({ bold: true })
        vals.forEach((v, j) => cg.getCell(r, 1 + j).value(v).style({ styleName: j === 0 ? 'total' : (j === 1 || j === 4) ? 'sub' : 'money' }))
      })
      cg.summaryRight = false
      cg.columnOutlines.group(1, 7) // level 0：全年[1..7]
      cg.columnOutlines.group(2, 3) // level 1：上半年[2..4]（小计2 + Q1,Q2）
      cg.columnOutlines.group(5, 3) // level 1：下半年[5..7]（小计5 + Q3,Q4）
      cg.applyOutlineVisibility()
      wb.appendSheet(cg)

      // ── ④ 行列·同时分组（双轴各三级）─────────────
      const dg = new M.Worksheet('④ 行列·同时分组', { rowCount: 20, colCount: 16, styleSheet: wb.styleSheet })
      dg.setColumnWidth(0, 130)
      dg.getCell(0, 0).value('行列同时多级分组').style({ styleName: 'title' })
      dg.addSpan(0, 0, 1, 5); dg.setRowHeight(0, 28)
      dg.getCell(1, 0).value('行 \\ 列').style({ styleName: 'hdr' })
      // 列头：B 合计 / C 组A小计 / D,E / F 组B小计 / G,H
      const dcHdr = ['合计', 'A小计', 'A-1', 'A-2', 'B小计', 'B-1', 'B-2']
      dcHdr.forEach((h, i) => { dg.setColumnWidth(1 + i, 80); dg.getCell(1, 1 + i).value(h).style({ styleName: 'hdr' }) })
      // 行头：行2 合计 / 行3 甲小计 / 行4,5 / 行6 乙小计 / 行7,8
      const drHdr = ['合计', '甲小计', '甲-1', '甲-2', '乙小计', '乙-1', '乙-2']
      for (let i = 0; i < drHdr.length; i++) {
        const r = 2 + i
        dg.getCell(r, 0).value(drHdr[i]).style({ bold: true })
        for (let c = 1; c <= 7; c++) dg.getCell(r, c).value((i + 1) * 100 + c).style({ styleName: 'money' })
      }
      dg.summaryBelow = false; dg.summaryRight = false
      // 行三级：合计[2..8] ⊃ 甲[3..5] / 乙[6..8]
      dg.rowOutlines.group(2, 7); dg.rowOutlines.group(3, 3); dg.rowOutlines.group(6, 3)
      // 列三级：合计[1..7] ⊃ A[2..4] / B[5..7]
      dg.columnOutlines.group(1, 7); dg.columnOutlines.group(2, 3); dg.columnOutlines.group(5, 3)
      dg.applyOutlineVisibility()
      wb.appendSheet(dg)

      // ── ⑤ 字体 · 背景色 · 边框 ─────────────────────
      const st = new M.Worksheet('⑤ 字体·背景·边框', { rowCount: 26, colCount: 10, styleSheet: wb.styleSheet })
      st.setColumnWidth(0, 150); st.setColumnWidth(1, 150); st.setColumnWidth(2, 150); st.setColumnWidth(3, 150)
      st.getCell(0, 0).value('字体 / 背景色 / 边框 样式集').style({ styleName: 'title' })
      st.addSpan(0, 0, 1, 4); st.setRowHeight(0, 30)

      // 区块 A：各类字体
      st.getCell(2, 0).value('字体').style({ styleName: 'hdr' }); st.addSpan(2, 0, 1, 4)
      st.getCell(3, 0).value('宋体 Serif').style({ fontFamily: 'SimSun, serif', fontSize: 14 })
      st.getCell(3, 1).value('黑体 Sans').style({ fontFamily: 'SimHei, sans-serif', fontSize: 14 })
      st.getCell(3, 2).value('楷体 Kai').style({ fontFamily: 'KaiTi, serif', fontSize: 14 })
      st.getCell(3, 3).value('等宽 Mono').style({ fontFamily: 'Consolas, monospace', fontSize: 14 })
      st.getCell(4, 0).value('加粗 Bold').style({ bold: true, fontSize: 15 })
      st.getCell(4, 1).value('斜体 Italic').style({ italic: true, fontSize: 15 })
      st.getCell(4, 2).value('下划线').style({ underline: true, fontSize: 15 })
      st.getCell(4, 3).value('删除线').style({ strikethrough: true, fontSize: 15 })
      st.getCell(5, 0).value('小 10px').style({ fontSize: 10 })
      st.getCell(5, 1).value('中 14px').style({ fontSize: 14 })
      st.getCell(5, 2).value('大 20px').style({ fontSize: 20 })
      st.getCell(5, 3).value('旋转 45°').style({ textRotation: 45, fontSize: 13 })
      st.setRowHeight(5, 40)

      // 区块 B：背景色 + 前景色
      st.getCell(7, 0).value('背景色 / 前景色').style({ styleName: 'hdr' }); st.addSpan(7, 0, 1, 4)
      const swatches = [
        ['红', '#ffffff', '#e15759'], ['橙', '#ffffff', '#f28e2b'], ['绿', '#ffffff', '#59a14f'], ['蓝', '#ffffff', '#4e79a7'],
        ['浅黄', '#7a5c00', '#fff3cd'], ['浅绿', '#0f5132', '#d1e7dd'], ['浅蓝', '#084298', '#cfe2ff'], ['浅灰', '#333333', '#e9ecef'],
      ]
      swatches.forEach(([label, fg, bg], i) => {
        const r = 8 + Math.floor(i / 4), c = i % 4
        st.getCell(r, c).value(label).style({ backColor: bg, foreColor: fg, hAlign: 'center', bold: true })
      })
      st.setRowHeight(8, 28); st.setRowHeight(9, 28)

      // 区块 C：各类边框
      st.getCell(11, 0).value('边框').style({ styleName: 'hdr' }); st.addSpan(11, 0, 1, 4)
      const bc = '#3b6cff'
      st.getCell(12, 0).value('细 thin').style({ hAlign: 'center', borders: { top: { style: 'thin', color: bc }, bottom: { style: 'thin', color: bc }, left: { style: 'thin', color: bc }, right: { style: 'thin', color: bc } } })
      st.getCell(12, 1).value('中 medium').style({ hAlign: 'center', borders: { top: { style: 'medium', color: bc }, bottom: { style: 'medium', color: bc }, left: { style: 'medium', color: bc }, right: { style: 'medium', color: bc } } })
      st.getCell(12, 2).value('粗 thick').style({ hAlign: 'center', borders: { top: { style: 'thick', color: bc }, bottom: { style: 'thick', color: bc }, left: { style: 'thick', color: bc }, right: { style: 'thick', color: bc } } })
      st.getCell(12, 3).value('双线 double').style({ hAlign: 'center', borders: { top: { style: 'double', color: bc }, bottom: { style: 'double', color: bc }, left: { style: 'double', color: bc }, right: { style: 'double', color: bc } } })
      st.getCell(13, 0).value('虚线 dashed').style({ hAlign: 'center', borders: { top: { style: 'dashed', color: '#e15759' }, bottom: { style: 'dashed', color: '#e15759' }, left: { style: 'dashed', color: '#e15759' }, right: { style: 'dashed', color: '#e15759' } } })
      st.getCell(13, 1).value('点线 dotted').style({ hAlign: 'center', borders: { top: { style: 'dotted', color: '#e15759' }, bottom: { style: 'dotted', color: '#e15759' }, left: { style: 'dotted', color: '#e15759' }, right: { style: 'dotted', color: '#e15759' } } })
      st.getCell(13, 2).value('仅下边框').style({ hAlign: 'center', borders: { bottom: { style: 'thick', color: '#59a14f' } } })
      st.getCell(13, 3).value('对角线').style({ hAlign: 'center', borders: { diagonalDown: { style: 'thin', color: '#333' }, diagonalUp: { style: 'thin', color: '#333' } } })
      st.setRowHeight(12, 32); st.setRowHeight(13, 32)
      wb.appendSheet(st)

      // ── ⑥ 图表集锦（11 类）─────────────────────────
      const ch = new M.Worksheet('⑥ 图表集锦', { rowCount: 46, colCount: 16, styleSheet: wb.styleSheet })
      ch.getCell(0, 0).value('图表集锦 · 11 类').style({ styleName: 'title' }); ch.addSpan(0, 0, 1, 4)
      // 通用类别 + 两系列数据 A2:C6
      const cgrid = [['月', '销售', '成本'], ['1月', 30, 18], ['2月', 45, 25], ['3月', 38, 22], ['4月', 52, 30]]
      for (let r = 0; r < cgrid.length; r++) for (let c = 0; c < 3; c++) ch.getCell(1 + r, c).value(cgrid[r][c])
      // OHLC 数据 E2:H5（stock）
      const ohlc = [['O', 'H', 'L', 'C'], [10, 14, 9, 12], [12, 15, 10, 11], [11, 13, 10, 13]]
      for (let r = 0; r < ohlc.length; r++) for (let c = 0; c < 4; c++) ch.getCell(1 + r, 4 + c).value(ohlc[r][c])
      wb.appendSheet(ch)

      wb.setActiveSheetIndex(0)
    })

    // 迷你图（sheet ①，B 列 = col 1）
    const dr = (r, c, n) => ({ row: r, col: c, rowCount: 1, colCount: n })
    el.setSparkline(2, 1, { type: 'line', dataRange: dr(0, 3, 8), markers: true, highLow: true })
    el.setSparkline(3, 1, { type: 'column', dataRange: dr(2, 3, 5) })
    el.setSparkline(4, 1, { type: 'winloss', dataRange: dr(1, 3, 8), negativeColor: '#e15759' })
    el.setSparkline(5, 1, { type: 'bullet', dataRange: dr(3, 3, 1), target: 60, color: '#59a14f' })
    el.setSparkline(6, 1, { type: 'area', dataRange: dr(0, 3, 8) })
    el.setSparkline(7, 1, { type: 'pie', dataRange: dr(2, 3, 5) })

    // 图表集锦（sheet ⑥ = index 5）：插 11 类图表，各锚不同格区
    el.setActiveSheet(5)
    const at = (r1, c1, r2, c2) => ({ fromRow: r1, fromCol: c1, toRow: r2, toCol: c2 })
    const cdr = { row: 1, col: 0, rowCount: 5, colCount: 3 } // A2:C6（含表头行/列）
    const hdr = { firstRowHeader: true, firstColHeader: true }
    el.insertChart(at(7, 0, 14, 3), { chartType: 'column', dataRange: cdr, title: '柱状 column', ...hdr, options: { legend: true } })
    el.insertChart(at(7, 4, 14, 7), { chartType: 'bar', dataRange: cdr, title: '条形 bar', ...hdr, options: { legend: true } })
    el.insertChart(at(7, 8, 14, 11), { chartType: 'line', dataRange: cdr, title: '折线 line', ...hdr, options: { legend: true, dataLabels: true } })
    el.insertChart(at(7, 12, 14, 15), { chartType: 'area', dataRange: cdr, title: '面积 area', ...hdr, options: { legend: true } })
    el.insertChart(at(15, 0, 22, 3), { chartType: 'pie', dataRange: cdr, title: '饼图 pie', ...hdr, options: { legend: true } })
    el.insertChart(at(15, 4, 22, 7), { chartType: 'doughnut', dataRange: cdr, title: '甜甜圈 doughnut', ...hdr, options: { legend: true } })
    el.insertChart(at(15, 8, 22, 11), { chartType: 'scatter', dataRange: cdr, title: '散点+趋势 scatter', firstRowHeader: true, options: { trendline: 'linear' } })
    el.insertChart(at(15, 12, 22, 15), { chartType: 'bubble', dataRange: cdr, title: '气泡 bubble', firstRowHeader: true })
    el.insertChart(at(23, 0, 30, 3), { chartType: 'radar', dataRange: cdr, title: '雷达 radar', ...hdr, options: { legend: true } })
    el.insertChart(at(23, 4, 30, 7), { chartType: 'stock', dataRange: { row: 1, col: 4, rowCount: 4, colCount: 4 }, title: 'K线 stock', firstRowHeader: true, firstColHeader: false })
    el.insertChart(at(23, 8, 30, 11), { chartType: 'combo', dataRange: cdr, title: '组合双轴 combo', ...hdr, options: { seriesTypes: ['column', 'line'], secondaryAxis: [1], dataLabels: true } })
    el.setActiveSheet(0)

    log('六 sheet：迷你图 / 行三级 / 列三级 / 行列双三级 / 字体背景边框 / 图表 11 类')
  },
  async checks (M, el) {
    const wb = el.getWorkbook()
    const sheets = wb.getSheets()
    const [spS, rgS, cgS, dgS, stS, chS] = sheets

    // ① 迷你图
    const sparkCount = spS.listSparklines().length
    const spCol = spS.getSparkline(3, 1)

    // ② 行多级分组：三组，最深 level=1（合计 0，甲/乙 1）
    const rGroups = rgS.rowOutlines.list()
    const rMax = rgS.rowOutlines.maxLevel()
    const rColGroups = rgS.columnOutlines.list().length // 应为 0（只有行分组）

    // ③ 列多级分组
    const cGroups = cgS.columnOutlines.list()
    const cMax = cgS.columnOutlines.maxLevel()
    const cRowGroups = cgS.rowOutlines.list().length // 应为 0

    // ④ 行列同时
    const dRMax = dgS.rowOutlines.maxLevel()
    const dCMax = dgS.columnOutlines.maxLevel()

    // ⑤ 字体/背景/边框
    const fontStyle = stS.getStyle(3, 0)         // 宋体 Serif
    const bgStyle = stS.getStyle(8, 0)           // 红底白字
    const borderThick = stS.getStyle(12, 2)      // 粗 thick 四边
    const borderDashed = stS.getStyle(13, 0)     // 虚线 dashed
    const borderDiag = stS.getStyle(13, 3)       // 对角线
    const rotated = stS.getStyle(5, 3)           // 旋转 45°

    // ⑥ 图表集锦
    const charts = chS.listFloatingObjects().filter((o) => o.kind === 'chart')
    const chartTypes = new Set(charts.map((o) => o.chart.chartType))

    // 折叠 + 快照往返（折叠行分组甲组；同时验证样式/图表随快照往返）
    el.setActiveSheet(1)
    el.collapseGroup('row', rgS.rowOutlines.list().findIndex((g) => g.start === 3), true)
    const collapsedBefore = el.getWorkbook().getSheets()[1].rowOutlines.list().find((g) => g.start === 3)?.collapsed
    const snap = el.getWorkbookJson()
    await el.setWorkbookJson(snap)
    await new Promise((r) => setTimeout(r, 40))
    const wb2 = el.getWorkbook()
    const rgS2 = wb2.getSheets()[1]
    const collapsedAfter = rgS2.rowOutlines.list().find((g) => g.start === 3)?.collapsed
    const rGroups2 = rgS2.rowOutlines.list().length
    const stS2 = wb2.getSheets()[4], chS2 = wb2.getSheets()[5]
    const rtBorder = stS2.getStyle(12, 2)?.borders?.top?.style
    const rtCharts = chS2.listFloatingObjects().filter((o) => o.kind === 'chart').length

    return [
      ['六个 sheet 齐全', sheets.length === 6, sheets.length],
      ['① 迷你图 6 格', sparkCount === 6, sparkCount],
      ['① 柱型迷你图存在', spCol?.type === 'column', spCol?.type],
      ['② 行分组 3 组 · 三级 maxLevel=1', rGroups.length === 3 && rMax === 1, rGroups.length + '/' + rMax],
      ['② 行分组 sheet 无列分组', rColGroups === 0, rColGroups],
      ['③ 列分组 3 组 · 三级 maxLevel=1', cGroups.length === 3 && cMax === 1, cGroups.length + '/' + cMax],
      ['③ 列分组 sheet 无行分组', cRowGroups === 0, cRowGroups],
      ['④ 双轴：行/列 maxLevel 均 =1', dRMax === 1 && dCMax === 1, dRMax + '/' + dCMax],
      ['⑤ 字体 fontFamily 生效', /serif/i.test(fontStyle?.fontFamily || ''), fontStyle?.fontFamily],
      ['⑤ 背景+前景色生效', bgStyle?.backColor === '#e15759' && bgStyle?.foreColor === '#ffffff', bgStyle?.backColor],
      ['⑤ 四边粗边框 thick', borderThick?.borders?.top?.style === 'thick' && borderThick?.borders?.right?.style === 'thick', borderThick?.borders?.top?.style],
      ['⑤ 虚线/对角线边框', borderDashed?.borders?.top?.style === 'dashed' && !!borderDiag?.borders?.diagonalDown, borderDashed?.borders?.top?.style],
      ['⑤ 文本旋转 45°', rotated?.textRotation === 45, rotated?.textRotation],
      ['⑥ 图表 11 个', charts.length === 11, charts.length],
      ['⑥ 覆盖 11 类图型', chartTypes.size === 11, chartTypes.size],
      ['折叠甲组生效 + 随快照往返', collapsedBefore === true && collapsedAfter === true, String(collapsedAfter)],
      ['快照往返保 3 组结构', rGroups2 === 3, rGroups2],
      ['快照往返保边框 + 11 图表', rtBorder === 'thick' && rtCharts === 11, rtBorder + '/' + rtCharts],
    ]
  },
}
