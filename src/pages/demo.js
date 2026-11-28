// Демо-книга: показывает форматы, формулы, ссылки между листами, таблицу-объект,
// график, объединения, закрепление и рамки. Тексты — на текущем языке.

import {emptySheet} from '@/redux/initialState'
import {presetFormat} from '@core/format/numfmt'
import {SheetDisplay} from '@core/format/display'
import {pivotLayout, pivotOutput} from '@core/pivot'
import {pivotLabels} from '@/i18n/pivotLabels'
import {t} from '@/i18n'

export function demoDocument() {
  // демо всегда в гривнах, на любом языке интерфейса
  const money = presetFormat('currency', '₴')
  const sales = emptySheet(t('demo.sheetSales'))
  const d = sales.dataState
  const s = sales.stylesState
  d['0:0'] = t('demo.title')
  sales.merges.push({r1: 0, c1: 0, r2: 0, c2: 6})
  s['0:0'] = {fontWeight: 'bold', fontSize: '16pt', textAlign: 'center', verticalAlign: 'middle', color: '#1F4E79'}
  sales.rowState[0] = 34
  const head = [t('demo.product'), t('demo.category'), t('demo.price'), t('demo.qty'), t('demo.sum'), t('demo.date'), t('demo.share')]
  head.forEach((h, c) => { d[`1:${c}`] = h })
  const rows = [
    [t('demo.p1'), t('demo.c1'), 1290, 14, '05.01.2025'],
    [t('demo.p2'), t('demo.c1'), 890, 31, '12.01.2025'],
    [t('demo.p3'), t('demo.c2'), 4590, 6, '19.01.2025'],
    [t('demo.p4'), t('demo.c2'), 2390, 11, '26.01.2025'],
    [t('demo.p5'), t('demo.c3'), 349, 58, '02.02.2025'],
    [t('demo.p6'), t('demo.c3'), 199, 75, '09.02.2025']
  ]
  rows.forEach((row, i) => {
    const r = i + 2
    const n = r + 1
    d[`${r}:0`] = row[0]
    d[`${r}:1`] = row[1]
    d[`${r}:2`] = String(row[2])
    d[`${r}:3`] = String(row[3])
    d[`${r}:4`] = `=C${n}*D${n}`
    d[`${r}:5`] = row[4]
    d[`${r}:6`] = `=E${n}/$E$9`
    s[`${r}:2`] = {numFmt: money}
    s[`${r}:4`] = {numFmt: money}
    s[`${r}:5`] = {numFmt: 'dd.mm.yyyy'}
    s[`${r}:6`] = {numFmt: '0.0%'}
  })
  d['8:0'] = t('demo.total')
  d['8:3'] = '=SUM(D3:D8)'
  d['8:4'] = '=SUM(E3:E8)'
  d['8:6'] = '=SUM(G3:G8)'
  const top = {style: 'medium', color: '#1F4E79'}
  for (let c = 0; c <= 6; c++) s[`8:${c}`] = {...s[`8:${c}`], fontWeight: 'bold', border: {top}, backgroundColor: '#DDEBF7'}
  s['8:4'] = {...s['8:4'], numFmt: money}
  s['8:6'] = {...s['8:6'], numFmt: '0%'}
  sales.tables.push({id: 'demo-table', name: t('demo.tableName'), range: {r1: 1, c1: 0, r2: 7, c2: 6}})
  // план и факт по категориям: отрицательное отклонение, значки, двухсерийный график
  d['10:0'] = t('demo.planTitle')
  s['10:0'] = {fontWeight: 'bold', fontSize: '12pt'}
  ;[t('demo.category'), t('demo.plan'), t('demo.fact'), t('demo.delta'), t('demo.pct')].forEach((h, c) => {
    d[`11:${c}`] = h
    s[`11:${c}`] = {fontWeight: 'bold', backgroundColor: '#1F4E79', color: '#FFFFFF'}
  })
  ;[[t('demo.c1'), 50000], [t('demo.c2'), 45000], [t('demo.c3'), 34000]].forEach(([cat, plan], i) => {
    const r = 12 + i
    const n = r + 1
    d[`${r}:0`] = cat
    d[`${r}:1`] = String(plan)
    d[`${r}:2`] = `=SUMIF(B3:B8,A${n},E3:E8)`
    d[`${r}:3`] = `=C${n}-B${n}`
    d[`${r}:4`] = `=C${n}/B${n}`
    for (const c of [1, 2, 3]) s[`${r}:${c}`] = {numFmt: money}
    s[`${r}:4`] = {numFmt: '0%'}
  })
  sales.charts.push({id: 'demo-chart', type: 'bar', title: t('demo.chartTitle'), range: {r1: 11, c1: 0, r2: 14, c2: 2}, x: 870, y: 50})
  sales.colState = {0: 170, 1: 120, 2: 110, 3: 110, 4: 120, 5: 100, 6: 80}
  sales.freeze = {rows: 2, cols: 0}
  // условное форматирование, примечание, проверка данных, автофильтр
  sales.condFormats = [
    {id: 'demo-cf1', range: {r1: 2, c1: 3, r2: 7, c2: 3}, rule: {type: 'cellIs', operator: 'greaterThan', formula1: '30', style: {backgroundColor: '#C6EFCE', color: '#006100'}}},
    {id: 'demo-cf2', range: {r1: 2, c1: 4, r2: 7, c2: 4}, rule: {type: 'dataBar', color: '#638EC6'}},
    {id: 'demo-cf3', range: {r1: 2, c1: 6, r2: 7, c2: 6}, rule: {type: 'colorScale', colors: ['#FFFFFF', '#63BE7B']}},
    {id: 'demo-cf4', range: {r1: 12, c1: 3, r2: 14, c2: 3}, rule: {type: 'dataBar', color: '#63BE7B', negativeColor: '#FF0000'}},
    {id: 'demo-cf5', range: {r1: 12, c1: 4, r2: 14, c2: 4}, rule: {type: 'iconSet', set: '3TrafficLights1', kind: 'number', thresholds: [0.95, 1.1]}},
    {id: 'demo-cf6', range: {r1: 2, c1: 3, r2: 7, c2: 3}, rule: {type: 'iconSet', set: '3Arrows'}}
  ]
  sales.comments = {'2:0': t('demo.note')}
  sales.validations = [{
    id: 'demo-dv', range: {r1: 2, c1: 1, r2: 7, c2: 1}, type: 'list',
    formula1: [t('demo.c1'), t('demo.c2'), t('demo.c3')].join(','), prompt: t('demo.dvPrompt')
  }]
  sales.autoFilter = {range: {r1: 1, c1: 0, r2: 7, c2: 6}, columns: {}}

  const sum = emptySheet(t('demo.sheetSummary'))
  const q = `'${sales.name.replace(/'/g, "''")}'`
  const sd = sum.dataState
  const ss = sum.stylesState
  sd['0:0'] = t('demo.byCategory')
  ss['0:0'] = {fontWeight: 'bold', fontSize: '13pt'}
  sd['1:0'] = t('demo.category')
  sd['1:1'] = t('demo.sum')
  sd['1:2'] = t('demo.count')
  ;[t('demo.c1'), t('demo.c2'), t('demo.c3')].forEach((cat, i) => {
    const r = i + 2
    sd[`${r}:0`] = cat
    sd[`${r}:1`] = `=SUMIF(${q}!B3:B8,A${r + 1},${q}!E3:E8)`
    sd[`${r}:2`] = `=COUNTIF(${q}!B3:B8,A${r + 1})`
    ss[`${r}:1`] = {numFmt: money}
  })
  for (let c = 0; c <= 2; c++) ss[`1:${c}`] = {fontWeight: 'bold', backgroundColor: '#1F4E79', color: '#FFFFFF'}
  sd['6:0'] = t('demo.best')
  sd['6:1'] = `=INDEX(${q}!A3:A8,MATCH(MAX(${q}!E3:E8),${q}!E3:E8,0))`
  sd['7:0'] = t('demo.avgPrice')
  sd['7:1'] = `=AVERAGE(${q}!C3:C8)`
  ss['7:1'] = {numFmt: money}
  sd['8:0'] = t('demo.lookup')
  sd['8:1'] = `=XLOOKUP("${t('demo.p3')}",${q}!A3:A8,${q}!D3:D8,"—")`
  sd['9:0'] = t('demo.days')
  sd['9:1'] = `=MAX(${q}!F3:F8)-MIN(${q}!F3:F8)`
  sd['10:0'] = t('demo.today')
  sd['10:1'] = '=TODAY()'
  ss['10:1'] = {numFmt: 'dd.mm.yyyy'}
  sd['11:0'] = t('demo.check')
  sd['11:1'] = `=IF(${q}!E9>100000,"${t('demo.planOk')}","${t('demo.planNo')}")`
  sd['12:0'] = t('demo.named')
  sd['12:1'] = `=SUM(${t('demo.nameRevenue')})`
  ss['12:1'] = {numFmt: money}
  sd['13:0'] = t('demo.spill')
  sd['13:1'] = `=SORT(UNIQUE(${q}!B3:B8))`
  // LET, своя функция LAMBDA через имя и подъём скалярной функции на массив
  sd['16:0'] = t('demo.let')
  sd['16:1'] = `=LET(s,SUM(${q}!E3:E8),n,SUM(${q}!D3:D8),s/n)`
  ss['16:1'] = {numFmt: money}
  sd['17:0'] = t('demo.lambda')
  sd['17:1'] = `=${t('demo.nameMarkup')}(B8)`
  ss['17:1'] = {numFmt: money}
  sd['18:0'] = t('demo.lift')
  sd['18:1'] = `=LEN(${q}!A3:A8)`
  sum.colState = {0: 300, 1: 150, 2: 90}
  for (let r = 2; r <= 4; r++) {
    for (let c = 0; c <= 2; c++) {
      ss[`${r}:${c}`] = {...ss[`${r}:${c}`], border: {bottom: {style: 'thin', color: '#BDD7EE'}}}
    }
  }
  sum.charts.push({id: 'demo-pie', type: 'pie', title: t('demo.pieTitle'), range: {r1: 2, c1: 0, r2: 4, c2: 1}, x: 600, y: 30})

  // динамика по месяцам со спарклайнами (линия и столбцы)
  d['16:0'] = t('demo.monthly')
  s['16:0'] = {fontWeight: 'bold', fontSize: '12pt'}
  const months = [1, 2, 3, 4, 5, 6].map(m => t('filter.month.' + m).slice(0, 3))
  ;[t('demo.category'), ...months, t('demo.trend'), t('demo.bars')].forEach((h, c) => {
    d[`17:${c}`] = h
    s[`17:${c}`] = {fontWeight: 'bold', backgroundColor: '#1F4E79', color: '#FFFFFF'}
  })
  const series = [
    [t('demo.c1'), [7200, 6800, 8100, 7600, 8900, 9400]],
    [t('demo.c2'), [9100, 8700, 8200, 9900, 8600, 9100]],
    [t('demo.c3'), [5100, 5600, 5300, 6200, 6600, 6400]]
  ]
  series.forEach(([cat, vals], i) => {
    const r = 18 + i
    d[`${r}:0`] = cat
    vals.forEach((v, j) => {
      d[`${r}:${j + 1}`] = String(v)
      s[`${r}:${j + 1}`] = {numFmt: '#,##0'}
    })
  })
  sales.sparklines = [
    {id: 'demo-spk1', type: 'line', location: {r1: 18, c1: 7, r2: 20, c2: 7}, source: {range: {r1: 18, c1: 1, r2: 20, c2: 6}}, color: '#376092', negativeColor: '#D00000', markers: true, highLow: true},
    {id: 'demo-spk2', type: 'column', location: {r1: 18, c1: 8, r2: 20, c2: 8}, source: {range: {r1: 18, c1: 1, r2: 20, c2: 6}}, color: '#4472C4', negativeColor: '#D00000', highLow: true}
  ]
  sales.colState = {...sales.colState, 7: 130, 8: 130}

  // сводная таблица по таблице продаж — на отдельном листе
  const pv = emptySheet(t('demo.sheetPivot'))
  const pivot = {
    id: 'demo-pivot', name: t('demo.pivotName'),
    source: {sheet: sales.name, range: {r1: 1, c1: 0, r2: 7, c2: 6}}, at: {r: 2, c: 0},
    // столбцы — месяцы по полю даты (поле группы идёт после семи исходных)
    rows: [1, 0], cols: [7], groups: [{field: 5, by: 'months'}],
    values: [{field: 4, agg: 'sum'}, {field: 4, agg: 'sum', show: 'total'}]
  }
  const disp = new SheetDisplay([sales])
  const {grid, names} = pivotLayout(pivot, (r, c) => disp.cell(0, r, c), pivotLabels())
  const out = pivotOutput(grid, pivot.at, vi => (vi === 0 ? money : undefined))
  pv.dataState = {'0:0': t('demo.pivotTitle'), ...out.cells}
  pv.stylesState = {'0:0': {fontWeight: 'bold', fontSize: '13pt'}, ...out.styles}
  pv.pivots = [{...pivot, area: out.area, names}]
  pv.colState = {0: 150, 1: 140, 2: 170, 3: 190, 4: 170, 5: 190, 6: 210, 7: 230}

  return {
    title: t('demo.docTitle'),
    openedDate: new Date().toJSON(),
    currentText: '',
    currentStyles: {},
    activeSheet: 0,
    sheets: [sales, sum, pv],
    names: [
      {name: t('demo.nameRevenue'), ref: `${q}!$E$3:$E$8`},
      {name: t('demo.nameMarkup'), ref: 'LAMBDA(x,x*1.2)'}
    ]
  }
}
