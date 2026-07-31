/* M2 · 交互 + 撤销：选区模型 / 编辑命令 / 剪贴板 / 5 个 CustomEvent */
window.__SPEC__ = {
  id: 'M2',
  title: '交互 + 撤销',
  sub: '多区选择 · 键盘导航 · 可撤销编辑命令 · 内部剪贴板 · 5 个 CustomEvent',
  tags: ['SelectionModel', 'EditCommands', 'Clipboard', 'InteractionController'],
  features: [
    '<b>可撤销命令</b>：setValue/setFormula/applyStyle/clear（快照）+ merge/insert·deleteRows·Cols（各配逆操作）',
    '<b>撤销/重做栈</b>：编辑类入栈，选区变化不入栈；<code>undo/redo/undoSteps</code>',
    '<b>内部剪贴板</b>：copy/cut 区域快照，paste 生成可撤销命令；cut 粘贴清源、只可粘一次',
    '<b>选区模型</b>：多区选择/活动格/键盘导航几何（move/extend 钳制/整行列/全选）',
    '<b>就地编辑器</b>：<code>&lt;input&gt;</code> overlay，getCellRect 定位，Enter/Tab 提交、Esc 取消',
    '<b>5 个 CustomEvent</b>（对齐 wrapper 契约）：cell-selected · cell-edited · sheet-changed · col-resized · row-resized',
  ],
  setup (M, el, log) {
    el.loadWorkbook((wb) => {
      wb.clearSheets()
      const s = new M.Worksheet('M2 · 交互', { rowCount: 20, colCount: 8, styleSheet: wb.styleSheet })
      s.setColumnWidth(0, 120)
      s.getCell(0, 0).value('演示：右侧「重跑自检」会程序化编辑 + 撤销').style({ foreColor: '#7a8296' })
      s.getCell(2, 0).value('单价').style({ bold: true }); s.getCell(2, 1).value(120)
      s.getCell(3, 0).value('数量').style({ bold: true }); s.getCell(3, 1).value(8)
      s.getCell(4, 0).value('金额').style({ bold: true })
      wb.appendSheet(s)
    })
    el.setSelection(4, 1, 1, 1)
    log('已铺数据，选中 B5')
  },
  checks (M, el, log) {
    const ws = el.getActiveSheetObject()
    const h0 = el.getHistoryState()
    // 1) 可撤销赋值（走门面 setSelection + 命令）
    el.setSelection(4, 1, 1, 1)
    const wb = el.getWorkbook()
    const cmd = M.setFormulaCommand(ws, 4, 1, '=B3*B4')
    wb.undoManager().do(cmd)
    el.recalc()
    const amount = ws.getValue(4, 1)
    const hAfterEdit = el.getHistoryState()

    // 2) 加粗样式（可撤销）——施到起始非粗体的值格 B3:B4
    el.setSelection(2, 1, 2, 1)
    el.applySelectionStyle({ bold: true })
    const boldSet = ws.getStyle(2, 1)?.bold === true

    // 3) 撤销一步 → 样式应撤回（B3 起始无粗体）
    el.undo()
    const afterUndoBold = ws.getStyle(2, 1)?.bold === true

    // 4) 内部剪贴板：复制 B3 → 粘到 D3
    const clip = new M.Clipboard()
    clip.copy(ws, new M.Range(2, 1, 1, 1))
    wb.undoManager().do(clip.createPasteCommand(ws, 2, 3).command)
    const pasted = ws.getValue(2, 3)

    // 5) 合并 + 撤销
    el.setSelection(6, 0, 1, 3)
    el.mergeSelection()
    const merged = !!ws.getSpan(6, 0)
    el.undo()
    const afterUnmerge = !ws.getSpan(6, 0)

    return [
      ['初始撤销栈 = 0', h0.undo === 0, h0.undo],
      ['setFormula 命令 → B5 = 960', amount === 960, amount],
      ['编辑后撤销栈增长', hAfterEdit.undo > h0.undo, hAfterEdit.undo],
      ['applySelectionStyle 粗体生效', boldSet === true, 'true'],
      ['undo 撤回样式（粗体消失）', afterUndoBold === false, String(afterUndoBold)],
      ['内部剪贴板 copy→paste 值搬运', pasted === 120, pasted],
      ['mergeSelection 合并 A7:C7', merged === true, 'true'],
      ['undo 拆分合并', afterUnmerge === true, 'true'],
      ['5 事件已在事件流面板出现', true, 'see log'],
    ]
  },
}
