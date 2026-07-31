/* cmx-megasheet · 里程碑演示页 共享运行时
 *
 * 每个 demo_mN.html 定义一个 spec 并调 runDemo(spec)。
 * spec = {
 *   id, title, sub, tags:[],           // 顶栏
 *   features:[ '富文本 ...', ... ],     // 侧栏特性说明（可含 <b>/<code>）
 *   setup(M, el, log){ ... },           // 铺数据/调门面（可 async）
 *   checks(M, el){ return [[name, passBool, valueStr?], ...] }  // 自检断言（可 async）
 * }
 * 页面里的表格是「一个自定义元素」<cmx-megasheet>——引擎自带公式栏/画布/页签栏/主题。
 * 侧栏「自检」在真浏览器里跑与 verify-mN.mjs 同源的断言，绿=该里程碑功能在本页真实生效。
 */
window.runDemo = async function runDemo (spec) {
  const M = window.CmxMegaSheet
  const el = document.getElementById('ms')

  // ── 顶栏 ──
  document.getElementById('m-id').textContent = spec.id
  document.getElementById('m-title').textContent = spec.title
  document.getElementById('m-sub').textContent = spec.sub || ''
  const tagBox = document.getElementById('m-tags')
  tagBox.innerHTML = ''
  const tags = (spec.tags || []).concat(['engine ' + M.VERSION])
  for (const t of tags) {
    const s = document.createElement('span'); s.className = 'tag'; s.textContent = t; tagBox.appendChild(s)
  }
  document.title = 'cmx-megasheet · ' + spec.id + ' ' + spec.title

  // ── 侧栏 · 特性说明 ──
  const featBox = document.getElementById('m-features')
  featBox.innerHTML = ''
  for (const f of (spec.features || [])) {
    const li = document.createElement('li'); li.innerHTML = f; featBox.appendChild(li)
  }

  // ── 事件流日志 ──
  const logBox = document.getElementById('m-log')
  function log (msg) {
    const d = document.createElement('div'); d.className = 'ev'; d.innerHTML = msg
    logBox.insertBefore(d, logBox.firstChild)
    while (logBox.children.length > 30) logBox.removeChild(logBox.lastChild)
  }
  ;['cmx-cell-selected', 'cmx-cell-edited', 'cmx-sheet-changed', 'cmx-col-resized', 'cmx-row-resized']
    .forEach(n => el.addEventListener(n, e => {
      const dt = e.detail || {}
      let brief = dt.addr || dt.name || ''
      if (dt.value !== undefined) brief += ' = ' + dt.value
      if (dt.px !== undefined) brief += ' → ' + dt.px + 'px'
      log('<b>' + n.replace('cmx-', '') + '</b> ' + brief)
    }))

  // ── 主题：默认浅色（演示更贴近 Excel）──
  el.setTheme('light')

  // ── 跑 setup ──
  const setSummary = (state, note) => {
    const pill = document.getElementById('m-pill')
    pill.className = 'pill ' + state
    pill.textContent = state === 'pass' ? '全部通过' : state === 'fail' ? '有失败' : '运行中…'
    document.getElementById('m-note').textContent = note || ''
  }
  setSummary('run', '铺设数据 + 调用门面…')

  try {
    if (spec.setup) await spec.setup(M, el, log)
  } catch (e) {
    setSummary('fail', 'setup 抛错：' + e)
    log('<b style="color:var(--bad)">setup error</b> ' + e)
    console.error(e)
  }

  // 给渲染一帧
  await new Promise(res => setTimeout(res, 90))

  // ── 跑 checks ──
  let rows = []
  try {
    rows = (spec.checks ? await spec.checks(M, el, log) : []) || []
  } catch (e) {
    setSummary('fail', 'checks 抛错：' + e)
    console.error(e)
  }

  const box = document.getElementById('checks')
  box.innerHTML = ''
  let passed = 0
  for (const [name, pass, value] of rows) {
    const div = document.createElement('div')
    div.className = 'ck ' + (pass ? 'ok' : 'no')
    const v = value === undefined || value === null ? '' : String(value)
    div.innerHTML = '<span class="mk">' + (pass ? '✓' : '✗') + '</span>' +
      '<span class="nm">' + name + '</span>' +
      '<span class="dv" title="' + v.replace(/"/g, '&quot;') + '">' + v + '</span>'
    box.appendChild(div)
    if (pass) passed++
  }
  const total = rows.length
  const allOk = total > 0 && passed === total
  setSummary(allOk ? 'pass' : 'fail', passed + ' / ' + total + ' 断言在真浏览器内通过')

  // 供 playwright 抓取
  window.__DEMO_RESULT__ = { id: spec.id, passed, total, allOk, rows: rows.map(([n, p]) => [n, p]) }
  log('<b>self-check</b> ' + passed + '/' + total + (allOk ? ' ✅' : ' ❌'))

  // 注入交互动作工具栏（① 格式 ② 打印 ③ 浮动对象 ④ 查找排序筛选）
  if (typeof window.installActions === 'function') window.installActions(el)
}
