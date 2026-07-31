/* M17 · 函数库大扩容 123→272 —— 断言同源 verify-m17.mjs（纯 formula 层，走 evaluateFormula） */
window.__SPEC__ = {
  id: 'M17',
  title: '函数库大扩容 123 → 272',
  sub: 'V3 第一步 · 对标 Excel「核心函数库」必备门槛：一次补 149 函数（数学/三角/财务/统计/数据库D/现代文本/引用），纯 formula 层零渲染改动',
  tags: ['functions', 'formula', 'excel-parity'],
  features: [
    '<b>数学/三角</b>（~55）：SIN/COS/TAN/ASIN/…/SINH/SEC/COT、PI/EXP/LN/LOG/LOG10、DEGREES/RADIANS、FACT/COMBIN/PERMUT、CEILING.MATH/…PRECISE、BASE/DECIMAL/ROMAN/ARABIC',
    '<b>财务</b>（~26）：PMT/FV/PV/NPER/RATE/IPMT/PPMT/CUMIPMT/CUMPRINC、NPV/IRR/MIRR/XNPV/XIRR、SLN/SYD/DDB/DB、EFFECT/NOMINAL',
    '<b>统计扩展</b>（~48）：GEOMEAN/HARMEAN/CORREL/SLOPE/INTERCEPT/RSQ/FORECAST、QUARTILE/PERCENTRANK、NORM.DIST/NORM.S.INV/STANDARDIZE',
    '<b>数据库 D 函数</b>（12）：DSUM/DGET/DCOUNT/DAVERAGE/DMAX/DMIN…（Lotus 致敬，条件区模型）',
    '<b>现代文本 + 引用</b>：TEXTBEFORE/TEXTAFTER/FIXED/DOLLAR/CLEAN、ADDRESS/INDIRECT、XOR/ERROR.TYPE',
    '<b>按族独立模块</b> <code>builtins/*.ts</code> spread 汇入，核心 123 字节不变；<code>BUILTIN_NAMES</code> 自动纳入',
    '<b>Tokenizer 顺修</b>：<code>LOG10(1000)</code> 曾被当引用（列 LOG 行 10）——紧跟 <code>(</code> 重判为函数调用，三向零回归',
  ],
  setup (M, el, log) {
    el.loadWorkbook((wb) => {
      wb.clearSheets()
      const s = new M.Worksheet('M17 · 函数库', { rowCount: 40, colCount: 12, styleSheet: wb.styleSheet })
      // A1:A5=1..5，B1:B5=2..10（B=2A，供 CORREL/SLOPE）
      for (let i = 0; i < 5; i++) { s.getCell(i, 0).value(i + 1); s.getCell(i, 1).value((i + 1) * 2) }
      // 数据库区 E1:G4（标题 Name/Cat/Qty），criteria I1:I2 (Cat=x)
      const db = [['Name', 'Cat', 'Qty'], ['a', 'x', 10], ['b', 'y', 20], ['c', 'x', 30]]
      for (let rr = 0; rr < db.length; rr++) for (let cc = 0; cc < 3; cc++) s.getCell(rr, 4 + cc).value(db[rr][cc])
      s.getCell(0, 8).value('Cat'); s.getCell(1, 8).value('x') // I1:I2 criteria
      s.getCell(0, 10).value(111) // K1 供 INDIRECT
      // 展示：把几个函数结果落格（看得见）
      s.getCell(7, 0).value('PMT月供'); s.getCell(7, 1).formula('=ROUND(PMT(0.005,360,-200000),2)')
      s.getCell(8, 0).value('相关系数'); s.getCell(8, 1).formula('=CORREL(A1:A5,B1:B5)')
      s.getCell(9, 0).value('DSUM(x)'); s.getCell(9, 1).formula('=DSUM(E1:G4,"Qty",I1:I2)')
      wb.appendSheet(s)
    })
    log('铺数据网格 + 数据库区 + 3 个函数落格（PMT/CORREL/DSUM）')
  },
  async checks (M, el) {
    const f = (src) => el.evaluateFormula(src, 20, 20) // 空白格求值，不污染
    const approx = (a, b) => typeof a === 'number' && Math.abs(a - b) < 0.01
    const count = M.BUILTIN_NAMES.length
    return [
      ['函数总数 ≥ 270', count >= 270, count],
      ['SIN(PI()/6) = 0.5', approx(f('=SIN(PI()/6)'), 0.5), f('=SIN(PI()/6)')],
      ['LOG10(1000) = 3（消歧）', f('=LOG10(1000)') === 3, f('=LOG10(1000)')],
      ['FACT(5) = 120', f('=FACT(5)') === 120, f('=FACT(5)')],
      ['ROMAN(1994) = MCMXCIV', f('=ROMAN(1994)') === 'MCMXCIV', f('=ROMAN(1994)')],
      ['PMT(0.005,360,-200000) ≈ 1199.10', approx(f('=PMT(0.005,360,-200000)'), 1199.10), Math.round(f('=PMT(0.005,360,-200000)') * 100) / 100],
      ['NPV(0.1,100,200,300) ≈ 481.59', approx(f('=NPV(0.1,100,200,300)'), 481.59), Math.round(f('=NPV(0.1,100,200,300)') * 100) / 100],
      ['IRR({-100,50,60,70}) ≈ 0.3387', approx(f('=IRR({-100,50,60,70})'), 0.3387), Math.round(f('=IRR({-100,50,60,70})') * 1e4) / 1e4],
      ['GEOMEAN(4,9) = 6', f('=GEOMEAN(4,9)') === 6, f('=GEOMEAN(4,9)')],
      ['NORM.S.DIST(1.96,TRUE) ≈ 0.975', approx(f('=NORM.S.DIST(1.96,TRUE)'), 0.975), Math.round(f('=NORM.S.DIST(1.96,TRUE)') * 1e3) / 1e3],
      ['CORREL(A1:A5,B1:B5) = 1（完美正相关）', f('=CORREL(A1:A5,B1:B5)') === 1, f('=CORREL(A1:A5,B1:B5)')],
      ['SLOPE(B1:B5,A1:A5) = 2（B=2A）', f('=SLOPE(B1:B5,A1:A5)') === 2, f('=SLOPE(B1:B5,A1:A5)')],
      ['DSUM(E1:G4,"Qty",I1:I2) = 40（x:10+30）', f('=DSUM(E1:G4,"Qty",I1:I2)') === 40, f('=DSUM(E1:G4,"Qty",I1:I2)')],
      ['TEXTBEFORE("a-b-c","-",2) = a-b', f('=TEXTBEFORE("a-b-c","-",2)') === 'a-b', f('=TEXTBEFORE("a-b-c","-",2)')],
      ['DOLLAR(-1234.5) = ($1,234.50)', f('=DOLLAR(-1234.5)') === '($1,234.50)', f('=DOLLAR(-1234.5)')],
      ['ADDRESS(2,3,2) = C$2', f('=ADDRESS(2,3,2)') === 'C$2', f('=ADDRESS(2,3,2)')],
      ['INDIRECT("K1") = 111', f('=INDIRECT("K1")') === 111, f('=INDIRECT("K1")')],
      ['新老混算 SUM(A1:A5)+GEOMEAN(4,9) = 21', f('=SUM(A1:A5)+GEOMEAN(4,9)') === 21, f('=SUM(A1:A5)+GEOMEAN(4,9)')],
    ]
  },
}
