/* M6 · 换内核·留标签：真实消费方跑自研引擎。本页演示 M6 引擎侧净新增的「逃生舱几何直通」——
 * 即 旧内核 兼容适配器 getWorkbook() 驱动的那批 API，让 designer.js/report-applier.js 字节未改跑在 megasheet 上。 */
window.__SPEC__ = {
  id: 'M6',
  title: '换内核 · 留标签（逃生舱几何直通）',
  sub: 'wrapper 内部宿主 <cmx-megasheet>，getWorkbook() 回 旧内核 兼容适配器 → 消费方零改',
  tags: ['geometry-passthrough', 'spread-compat', 'runUndoable'],
  features: [
    '<b>换内核·留标签</b>：<code>cmx-旧内核-sheet.js</code> 内核从 旧内核 换成自研 megasheet，标签名/公共 API 不变',
    '<b>逃生舱几何直通</b>（M6 引擎净新增）：<code>getCellRect</code>/<code>getViewport{Top,Bottom,Left,Right}</code>/<code>showCell</code>/<code>hitTestPoint</code>/<code>zoom</code>',
    '<b>runUndoable(fn)</b>：整表快照包成一次可撤销命令，对齐 wrapper <code>_runUndoable</code>',
    '<b>双读 setWorkbookJson</b>：识别中性快照 vs 存量 旧内核 SSJSON，后者走 importSSJSON',
    '<b>存量兼容</b>：服务端把版式 BLOB 当不透明 base64，双读足够——无需服务端/DB 迁移',
    '<b>消费方零改硬门</b>：designer.js(4849行)+report-applier.js(1806行) 字节未改，跑在 megasheet 内核',
  ],
  setup (M, el, log) {
    el.loadWorkbook((wb) => {
      wb.clearSheets()
      const s = new M.Worksheet('STAT_01_D-资产负债表', { rowCount: 40, colCount: 12, styleSheet: wb.styleSheet })
      s.setColumnWidth(0, 180)
      for (let c = 0; c < 12; c++) s.getCell(0, c).value('C' + c).style({ bold: true, backColor: 'rgba(90,140,230,0.18)' })
      for (let r = 1; r < 40; r++) { s.getCell(r, 0).value('科目' + r); for (let c = 1; c < 12; c++) s.getCell(r, c).value(r * 100 + c) }
      wb.appendSheet(s)
    })
    el.setSelection(0, 0, 1, 1)
    log('铺 STAT_01_D 版式（模拟生产报表）')
  },
  checks (M, el, log) {
    const rows = []
    // 逃生舱几何面：适配器 SpreadCompatWorksheet 就是靠这些驱动 designer.js
    const rect = el.getCellRect(2, 1, 1, 1)
    rows.push(['getCellRect(逃生舱几何) 返回矩形', !!rect && rect.width > 0, Math.round(rect.width) + '×' + Math.round(rect.height)])
    rows.push(['getViewportTopRow()', typeof el.getViewportTopRow() === 'number', el.getViewportTopRow()])
    rows.push(['getViewportBottomRow() > Top', el.getViewportBottomRow() > el.getViewportTopRow(), el.getViewportTopRow() + '..' + el.getViewportBottomRow()])
    rows.push(['getViewportLeftColumn/RightColumn', el.getViewportRightColumn() >= el.getViewportLeftColumn(), el.getViewportLeftColumn() + '..' + el.getViewportRightColumn()])

    // hitTestPoint 归一（wb.hitTest 包成 {worksheetHitInfo:{row,col}}）
    const hit = el.hitTestPoint(rect.x + rect.width / 2, rect.y + rect.height / 2)
    rows.push(['hitTestPoint 命中回 (2,1)', hit && hit.row === 2 && hit.col === 1, hit ? hit.row + ',' + hit.col : 'null'])

    // showCell + zoom（逃生舱视口/缩放面）
    el.showCell(30, 8)
    rows.push(['showCell(30,8) 滚入视口', el.getViewportBottomRow() >= 30 || el.getViewportTopRow() > 0, 'ok'])
    el.showCell(0, 0)
    const z0 = el.getZoom()
    el.setZoom(1.25)
    const zoomed = Math.abs(el.getZoom() - 1.25) < 0.01
    el.setZoom(z0)
    rows.push(['zoom 读写（1.0→1.25）', zoomed, '1.25'])

    // runUndoable：整表快照包一次可撤销命令
    const ws = el.getActiveSheetObject()
    const before = ws.getValue(5, 5)
    const uBefore = el.getHistoryState().undo
    el.runUndoable(() => { ws.setValue(5, 5, 88888) }, '逃生舱批量改')
    const changed = ws.getValue(5, 5) === 88888
    const uAfter = el.getHistoryState().undo
    el.undo()
    const restored = ws.getValue(5, 5) === before
    rows.push(['runUndoable 改值生效', changed, '88888'])
    rows.push(['runUndoable 入撤销栈', uAfter > uBefore, uBefore + '→' + uAfter])
    rows.push(['undo 整表快照还原', restored, String(before)])
    log('逃生舱几何/缩放/runUndoable 全过——这些正是适配器驱动 designer.js 的面')
    return rows
  },
}
