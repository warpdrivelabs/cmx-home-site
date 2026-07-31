/* M4 · io 层：中性快照 / JSON / SSJSON 双读 / 零依赖 ZIP+inflate / XLSX 往返 */
window.__SPEC__ = {
  id: 'M4',
  title: 'io 层 · 快照 / JSON / SSJSON / XLSX',
  sub: '零依赖手写 ZIP+inflate · XLSX 导出/导入(openpyxl 互通) · 存量 SSJSON 双读 · src 浏览器纯净',
  tags: ['snapshot', 'ssjson', 'zip', 'xlsx'],
  features: [
    '<b>中性快照</b>：不含视图色/大纲派生态，<code>toJSON</code>/<code>fromJSON</code> 全往返（含嵌套行分组）',
    '<b>零依赖 XLSX</b>：<code>exportXlsx</code>/<code>importXlsx</code>——值/公式+缓存值/字体/对齐/填充/边框/数字格式/合并/多表',
    '<b>工业工具互通</b>：导出文件 Python openpyxl 逐项读对；反向读 openpyxl 造的文件',
    '<b>存量 SSJSON 双读</b>：<code>importSSJSON</code> 读旧 旧内核 版式，无需服务端/DB 迁移',
    '<b>手写 ZIP + inflate</b>：<code>zipSync</code>/<code>unzipSync</code> + raw DEFLATE 解压（固定+动态 Huffman）',
    '<b>src 浏览器纯净</b>：io 层无 node 类型，双 tsconfig 分治',
  ],
  setup (M, el, log) {
    el.loadWorkbook((wb) => {
      wb.clearSheets()
      wb.styleSheet.define('money', { formatter: '#,##0.00', hAlign: 'right' })
      const bs = new M.Worksheet('资产负债表', { rowCount: 20, colCount: 6, styleSheet: wb.styleSheet })
      bs.setColumnWidth(0, 160)
      bs.getCell(0, 0).value('科目').style({ bold: true })
      bs.getCell(0, 2).value('期末余额').style({ bold: true })
      ;[['货币资金', 885000], ['应收账款', 432000], ['存货', 267000]]
        .forEach(([n, v], i) => { const r = i + 1; bs.getCell(r, 0).value(n); bs.getCell(r, 2).value(v).style({ styleName: 'money' }) })
      bs.getCell(4, 0).value('合计').style({ bold: true })
      bs.getCell(4, 2).formula('=SUM(C2:C4)').style({ styleName: 'money', bold: true })
      // 嵌套行分组（快照保真验证点）：外组行1..3明细，summaryBelow=false 汇总在行1
      bs.summaryBelow = false
      bs.rowOutlines.group(1, 3)
      bs.applyOutlineVisibility()
      wb.appendSheet(bs)
      wb.appendSheet(new M.Worksheet('利润表', { rowCount: 12, colCount: 4, styleSheet: wb.styleSheet }))
      wb.setActiveSheetIndex(0)
    })
    log('铺 2 表 + 公式合计 + 行分组')
  },
  async checks (M, el, log) {
    const ws0 = el.getActiveSheetObject()
    const sumBefore = ws0.getValue(4, 2)
    const names = () => el.getWorkbook().getSheets().map(s => s.name())
    const sheetsBefore = names().join(',')

    // ── JSON 往返（含分组保真）先做：趁原簿分组还在（XLSX 不序列化 outline 分组）──
    const json = el.toJSON(true)
    const jsonHasBothSheets = json.includes('资产负债表') && json.includes('利润表')
    const groupsBefore = el.getActiveSheetObject().rowOutlines.list().length
    el.fromJSON(json)
    await new Promise(r => setTimeout(r, 30))
    const groupsAfter = el.getActiveSheetObject().rowOutlines.list().length

    // ── XLSX 往返（值/公式/样式/多表保真）──
    const xlsx = el.exportXlsx()
    const magicPK = xlsx[0] === 0x50 && xlsx[1] === 0x4b
    el.importXlsx(xlsx)
    await new Promise(r => setTimeout(r, 40))
    const wsX = el.getActiveSheetObject()
    const a1AfterXlsx = String(wsX.getValue(0, 0))
    const cellAfterXlsx = Number(wsX.getValue(2, 2)) // 应收账款期末 432000（行索引 2）
    const sumAfterXlsx = wsX.getValue(4, 2)          // 公式重算 1584000
    const sheetsAfterXlsx = names().join(',')

    log('JSON 往返分组 ' + groupsBefore + '→' + groupsAfter + ' · XLSX ' + xlsx.length + ' bytes（PK 头）')
    return [
      ['SUM(C2:C4) = 1,584,000', sumBefore === 1584000, sumBefore],
      ['导出前 2 表', sheetsBefore === '资产负债表,利润表', sheetsBefore],
      ['XLSX 有 PK 魔数', magicPK === true, '0x' + xlsx[0].toString(16) + xlsx[1].toString(16)],
      ['XLSX 非平凡大小', xlsx.length > 500, xlsx.length + 'B'],
      ['导入后 A1 保真', a1AfterXlsx === '科目', a1AfterXlsx],
      ['导入后数值格保真 432000', cellAfterXlsx === 432000, cellAfterXlsx],
      ['导入后公式重算 1,584,000', sumAfterXlsx === 1584000, sumAfterXlsx],
      ['导入后仍 2 表', sheetsAfterXlsx === '资产负债表,利润表', sheetsAfterXlsx],
      ['JSON 含两表名', jsonHasBothSheets === true, 'true'],
      ['JSON 往返行分组保真', groupsAfter === groupsBefore && groupsBefore > 0, groupsBefore + '→' + groupsAfter],
    ]
  },
}
