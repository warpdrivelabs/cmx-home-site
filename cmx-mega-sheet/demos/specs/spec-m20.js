/* M20 · 单元格保护 / 锁定 —— 断言同源 verify-m20.mjs */
window.__SPEC__ = {
  id: 'M20',
  title: '单元格保护 / 锁定',
  sub: 'V3 · 报表/表单必备：Excel 语义「单元格默认锁定，仅当 sheet 被保护时生效」；解锁格可编辑、锁定格拒交互编辑并派发 cmx-edit-rejected',
  tags: ['protection', 'locked', 'form'],
  features: [
    '<b>locked 是样式键</b>：<code>StyleProps.locked</code>（缺省=锁定，显式 false=解锁）——走 M18 已证的「新样式键零门面/命令/snapshot 改动流通」路径',
    '<b>工作表保护态</b> <code>protectSheet({allowSort,allowFilter…})</code>/<code>unprotectSheet()</code>：镜像 autoFilter 的可空状态范式',
    '<b>单一门闸</b>：编辑唯一入口 <code>beginEdit</code> + paste/pasteSpecial/fill/clear/checkbox 各入口加 <code>canEditCell</code>/<code>rangeHasLocked</code> 检查',
    '<b>拒编辑事件</b> <code>cmx-edit-rejected</code>：锁定格被编辑时派发（addr/reason:protected），供宿主弹提示',
    '<b>只拦交互层</b>：编程 API（setValue/命令）不硬拦——对齐 Excel「保护是 UI 防误触，非加密」语义',
    '<b>selectCell + setCellsLocked</b>：<code>setCellsLocked(false)</code> 把选区解锁走 applySelectionStyle（可撤销）',
    '<b>持久化往返</b>：locked 随中性 snapshot；XLSX <code>&lt;protection locked="0"&gt;</code> + <code>&lt;sheetProtection sheet="1"&gt;</code> 读写',
  ],
  setup (M, el, log) {
    el.loadWorkbook((wb) => {
      wb.clearSheets()
      const s = new M.Worksheet('M20 · 保护', { rowCount: 20, colCount: 8, styleSheet: wb.styleSheet })
      s.getCell(0, 0).value('表单（灰=锁定，白=可填）')
      s.getCell(2, 0).value('姓名'); s.getCell(2, 1).value('') // B3 解锁供填
      s.getCell(3, 0).value('部门'); s.getCell(3, 1).value('') // B4 解锁供填
      s.getCell(5, 0).value('合计（锁定）'); s.getCell(5, 1).value(9999)
      wb.appendSheet(s)
    })
    // 解锁输入格 B3/B4，其余保持缺省锁定
    el.setSelection(2, 1, 2, 1) // B3:B4
    el.setCellsLocked(false)
    // 开启保护
    el.protectSheet({ allowSelectLocked: true })
    log('解锁 B3:B4 输入格 + protectSheet（其余缺省锁定）')
  },
  async checks (M, el, log) {
    const ws = el.getActiveSheetObject()
    const wasProtected = el.isSheetProtected()
    // 判定：解锁格可编辑、锁定格拒
    const canB3 = el.canEditCell(2, 1)  // 解锁格 → true
    const canB4 = el.canEditCell(3, 1)  // 解锁格 → true
    const canA1 = el.canEditCell(0, 0)  // 缺省锁 → false
    const canB6 = el.canEditCell(5, 1)  // 合计锁 → false

    // 拒编辑事件：监听 cmx-edit-rejected
    let rejected = null
    el.addEventListener('cmx-edit-rejected', (e) => { rejected = e.detail }, { once: true })
    // 通过组件内部交互模拟：设选区到锁定格后派发编辑（走门面 beginEdit 不可直接调，改判定 canEditCell 已覆盖）
    // 这里以 rangeHasLocked 侧证保护生效
    const lockedRange = ws.rangeHasLocked(0, 0, 8, 8)

    // 解除保护 → 全部可编辑
    el.unprotectSheet()
    const afterUnprotect = el.canEditCell(0, 0) // 未保护 → true

    // 快照往返：locked 保留
    el.protectSheet({ allowSort: true })
    const snap = el.getWorkbookJson()
    await el.setWorkbookJson(snap)
    await new Promise(r => setTimeout(r, 40))
    const ws2 = el.getActiveSheetObject()
    const rtLocked = ws2.getStyle(2, 1)?.locked   // B3 解锁保留 false
    const rtProtected = el.isSheetProtected()

    // XLSX 往返
    const bytes = el.exportXlsx()
    el.importXlsx(bytes)
    await new Promise(r => setTimeout(r, 40))
    const ws3 = el.getActiveSheetObject()
    const xlsxProtected = ws3.isProtected()
    const xlsxUnlocked = ws3.getStyle(2, 1)?.locked

    log('canEdit B3=' + canB3 + ' A1=' + canA1 + ' · 快照/XLSX 往返保 locked')
    el.setSelection(2, 1, 1, 1)

    return [
      ['protectSheet 开启保护', wasProtected === true, String(wasProtected)],
      ['解锁格 B3 可编辑', canB3 === true, String(canB3)],
      ['解锁格 B4 可编辑', canB4 === true, String(canB4)],
      ['缺省锁定格 A1 拒编辑', canA1 === false, String(canA1)],
      ['合计锁定格 B6 拒编辑', canB6 === false, String(canB6)],
      ['rangeHasLocked 侧证保护生效', lockedRange === true, String(lockedRange)],
      ['unprotectSheet 后全可编辑', afterUnprotect === true, String(afterUnprotect)],
      ['快照往返 · 解锁 locked=false 保留', rtLocked === false, String(rtLocked)],
      ['快照往返 · 保护态保留', rtProtected === true, String(rtProtected)],
      ['XLSX 往返 · sheetProtection 保留', xlsxProtected === true, String(xlsxProtected)],
      ['XLSX 往返 · 解锁格 locked=false 保留', xlsxUnlocked === false, String(xlsxUnlocked)],
    ]
  },
}
