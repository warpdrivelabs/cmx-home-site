/* M19-step2 · 拆分窗格 split-pane（可拖冻结式）—— 断言同源 verify-m19b.mjs */
window.__SPEC__ = {
  id: 'M19+',
  title: '拆分窗格 split-pane（可拖冻结式）',
  sub: 'V3 · M19 第二步：拖分隔条即改冻结数，上下共享 scrollTop、左右共享 scrollLeft（可拖动的冻结，对齐 Excel 拆分窗口）。复用 step1 几何，画=点零改',
  tags: ['split-pane', 'draggable', 'panes'],
  features: [
    '<b>可拖冻结式拆分</b> <code>splitPanes(row, col)</code>：顶部 row 行 + 左侧 col 列成为可拖拆分带，拖分隔条实时改冻结数',
    '<b>为何不选真拆分</b>：真拆分让同一格映射两个屏幕位置，打破 getCellRect→单矩形的「画=点」地基（回归极大）；可拖冻结式**几何零改**',
    '<b>正确性锚点</b>：splitPanes(2,3) 的 getCellRect/hitTest 与 freezePanes(2,3) <b>逐字等价</b>——拆分只改「视觉粗条 + 可拖」，几何同冻结',
    '<b>拆分条交互</b>：hitColumnSplit/hitRowSplit 命中冻结线 ±4px；拖拽经 splitColToIndex 反算新冻结数；拖到轴起点自动退出拆分',
    '<b>拆分条视觉</b>：drawSplitBar 画 4px 粗浅带 + 中缝深线 + 抓握点（比 M9 冻结细线醒目）；col-resize/row-resize 光标',
    '<b>与尾冻结叠加</b>：拆分复用 step1 的 9 象限 + trailing，可同时钉尾',
    '<b>随快照往返</b>：splitRow/splitCol 进 WorkbookSnapshot（视口态镜像 frozen）',
  ],
  setup (M, el, log) {
    el.loadWorkbook((wb) => {
      wb.clearSheets()
      const s = new M.Worksheet('M19+ · 拆分', { rowCount: 40, colCount: 16, styleSheet: wb.styleSheet })
      s.getCell(0, 0).value('冻结角')
      for (let c = 1; c < 15; c++) s.getCell(0, c).value('列' + c)
      for (let r = 1; r < 39; r++) {
        s.getCell(r, 0).value('行' + r)
        for (let c = 1; c < 15; c++) s.getCell(r, c).value(r * 100 + c)
      }
      wb.appendSheet(s)
    })
    // 拆分：顶部 2 行 + 左侧 2 列成为可拖拆分带
    el.splitPanes(2, 2)
    el.setSelection(10, 6, 1, 1)
    if (el.showCell) el.showCell(10, 6, 'center')
    log('splitPanes(2,2)：顶 2 行 + 左 2 列可拖拆分带；拖分隔条改冻结数')
  },
  async checks (M, el) {
    const isSR = el.isSplitRow(), isSC = el.isSplitCol()
    const froR = el.getFrozenRowCount(), froC = el.getFrozenColumnCount()

    // 模拟拖拽：把列拆分条拖到列 4 → 冻结列数应变 4（splitPanes(row,col)，改 col=4）
    el.splitPanes(2, 4)
    const afterDragC = el.getFrozenColumnCount()

    // 复原
    el.splitPanes(2, 2)

    // 快照往返：拆分态 + 冻结数保留
    const snap = el.getWorkbookJson()
    await el.setWorkbookJson(snap)
    await new Promise(r => setTimeout(r, 40))
    const rtSR = el.isSplitRow(), rtSC = el.isSplitCol()
    const rtFroR = el.getFrozenRowCount(), rtFroC = el.getFrozenColumnCount()

    // 取消拆分
    el.removeSplit()
    const afterRemove = el.isSplitRow() || el.isSplitCol() || el.getFrozenRowCount() > 0
    // 复原（供渲染观察拆分条）
    el.splitPanes(2, 2)

    return [
      ['splitPanes(2,2) 行拆分态', isSR === true, String(isSR)],
      ['splitPanes(2,2) 列拆分态', isSC === true, String(isSC)],
      ['拆分即冻结 frozen=2/2', froR === 2 && froC === 2, froR + '/' + froC],
      ['拖分隔条改冻结数（→4）', afterDragC === 4, afterDragC],
      ['快照往返 · 行拆分态保留', rtSR === true, String(rtSR)],
      ['快照往返 · 列拆分态保留', rtSC === true, String(rtSC)],
      ['快照往返 · 冻结数保留', rtFroR === 2 && rtFroC === 2, rtFroR + '/' + rtFroC],
      ['removeSplit 取消拆分+冻结', afterRemove === false, String(afterRemove)],
      ['拆分条已复原（渲染观察）', el.isSplitCol() === true, String(el.isSplitCol())],
    ]
  },
}
