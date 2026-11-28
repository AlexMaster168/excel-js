import {describe, expect, it} from 'vitest'
import {emptySheet} from '@/redux/initialState'
import type {ColumnFilter, SheetState} from '@/redux/types'
import {SheetDisplay} from '@core/format/display'
import {CondFormatter} from '@core/format/condFormat'
import {customFiltersXml, hiddenByFilter, matchCondition, parseCustomFilters} from '@core/format/filter'
import {ICON_SET_NAMES, iconSvg} from '@core/format/icons'
import {chartDataFromRange, chartLayout} from '@core/chart/data'
import {renderChartSvg} from '@core/chart/render'
import {chartXml, parseChartXml} from '@core/xlsx/charts'

function sheet(data: Record<string, string>): SheetState {
  const s = emptySheet('S')
  s.dataState = data
  return s
}

const count = (svg: string, tag: string) => (svg.match(new RegExp(`<${tag}[\\s>]`, 'g')) || []).length

describe('наборы значков и гистограммы с отрицательными', () => {
  const s = sheet({'0:0': '-50', '1:0': '0', '2:0': '25', '3:0': '50', '4:0': '100'})
  const rg = {r1: 0, c1: 0, r2: 4, c2: 0}
  const run = (rules: SheetState['condFormats']) => {
    const sh = {...s, condFormats: rules}
    return new CondFormatter(sh, 0, new SheetDisplay([sh]))
  }

  it('значок по процентам диапазона (33/67 по умолчанию)', () => {
    const f = run([{id: 'i', range: rg, rule: {type: 'iconSet', set: '3Arrows'}}])
    // min -50, max 100: пороги -0.5 и 50.5 (33 % и 67 %, как в Excel)
    expect([0, 1, 2, 3, 4].map(r => f.cell(r, 0)?.icon?.index)).toEqual([0, 1, 1, 1, 2])
  })

  it('числовые пороги, обратный порядок, только значок', () => {
    const f = run([{id: 'i', range: rg, rule: {type: 'iconSet', set: '3TrafficLights1', kind: 'number', thresholds: [1, 60], reverse: true, showValue: false}}])
    expect([0, 2, 4].map(r => f.cell(r, 0)?.icon?.index)).toEqual([2, 1, 0])
    expect(f.cell(0, 0)?.icon?.hideValue).toBe(true)
  })

  it('процентиль', () => {
    const f = run([{id: 'i', range: rg, rule: {type: 'iconSet', set: '5Rating', kind: 'percentile', thresholds: [20, 40, 60, 80]}}])
    expect([0, 1, 2, 3, 4].map(r => f.cell(r, 0)?.icon?.index)).toEqual([0, 1, 2, 3, 4])
  })

  it('гистограмма: ось в позиции нуля, отрицательные влево красным', () => {
    const f = run([{id: 'b', range: rg, rule: {type: 'dataBar', color: '#638EC6'}}])
    const neg = f.cell(0, 0)!.bar!
    const pos = f.cell(4, 0)!.bar!
    expect(neg.axis).toBeCloseTo(1 / 3)
    expect([neg.from, neg.to, neg.negative, neg.color]).toEqual([0, neg.axis, true, '#FF0000'])
    expect([pos.from, pos.to, pos.negative]).toEqual([pos.axis, 1, undefined])
  })

  it('гистограмма без отрицательных — от левого края, без оси', () => {
    const sh = sheet({'0:0': '10', '1:0': '20'})
    sh.condFormats = [{id: 'b', range: {r1: 0, c1: 0, r2: 1, c2: 0}, rule: {type: 'dataBar', color: '#000000'}}]
    const f = new CondFormatter(sh, 0, new SheetDisplay([sh]))
    expect(f.cell(0, 0)!.bar).toEqual({from: 0, to: 0.5, color: '#000000'})
  })

  it('у каждого набора есть SVG всех значков', () => {
    for (const set of ICON_SET_NAMES) expect(iconSvg(set, 0)).toContain('<svg')
  })
})

describe('условия автофильтра', () => {
  it('операторы сравнения, текста и маски', () => {
    const m = (op: Parameters<typeof matchCondition>[0]['op'], value: string, text: string, v: number | string | null = text) =>
      matchCondition({op, value}, text, v)
    expect(m('greaterThan', '100', '150', 150)).toBe(true)
    expect(m('greaterThan', '100', '50', 50)).toBe(false)
    expect(m('lessThanOrEqual', '1,5', '1,5', 1.5)).toBe(true)
    expect(m('greaterThan', '100', 'текст')).toBe(false)
    expect(m('beginsWith', 'ки', 'Киев')).toBe(true)
    expect(m('notContains', 'ев', 'Киев')).toBe(false)
    expect(m('endsWith', 'ов', 'Львов')).toBe(true)
    expect(m('equal', 'к*в', 'Киев')).toBe(true)
    expect(m('equal', 'К?ев', 'Киев')).toBe(true)
    expect(m('notEqual', '', '')).toBe(false)
  })

  it('И / ИЛИ и скрытые строки', () => {
    const s = sheet({'0:0': 'Сумма', '1:0': '5', '2:0': '50', '3:0': '500', '4:0': ''})
    const range = {r1: 0, c1: 0, r2: 4, c2: 0}
    const d = new SheetDisplay([s])
    const between: ColumnFilter = {custom: {and: true, items: [{op: 'greaterThanOrEqual', value: '10'}, {op: 'lessThanOrEqual', value: '100'}]}}
    const outside: ColumnFilter = {custom: {and: false, items: [{op: 'lessThan', value: '10'}, {op: 'greaterThan', value: '100'}]}}
    expect(hiddenByFilter(d, 0, range, {0: between})).toEqual([1, 3, 4])
    expect(hiddenByFilter(d, 0, range, {0: outside})).toEqual([2, 4])
  })

  it('customFilters в файле и обратно (маски -> текстовые операторы)', () => {
    const custom = {and: false, items: [{op: 'beginsWith', value: 'Ки'}, {op: 'notContains', value: 'ев'}]} as const
    const xml = customFiltersXml({...custom, items: [...custom.items]})
    expect(xml).toBe('<customFilters><customFilter val="Ки*"/><customFilter operator="notEqual" val="*ев*"/></customFilters>')
    expect(parseCustomFilters(xml)).toEqual(custom)
    const num = customFiltersXml({and: true, items: [{op: 'greaterThan', value: '1,5'}, {op: 'endsWith', value: 'x'}]})
    expect(num).toBe('<customFilters and="1"><customFilter operator="greaterThan" val="1.5"/><customFilter val="*x"/></customFilters>')
  })
})

describe('графики с несколькими сериями', () => {
  const s = sheet({
    '0:0': 'Месяц', '0:1': 'План', '0:2': 'Факт',
    '1:0': 'Янв', '1:1': '10', '1:2': '12',
    '2:0': 'Фев', '2:1': '20', '2:2': '18',
    '3:0': 'Мар', '3:1': '30', '3:2': '33'
  })
  const range = {r1: 0, c1: 0, r2: 3, c2: 2}
  const read = (r: number, c: number) => {
    const d = new SheetDisplay([s]).cell(0, r, c)
    return {text: d.text, value: d.value}
  }

  it('столбцы — серии, шапка — их названия', () => {
    expect(chartDataFromRange(s, range, read)).toEqual({
      labels: ['Янв', 'Фев', 'Мар'],
      values: [10, 20, 30],
      series: [{name: 'План', values: [10, 20, 30]}, {name: 'Факт', values: [12, 18, 33]}]
    })
    expect(chartLayout(range, read).series.map(x => x.name)).toEqual([{r: 0, c: 1}, {r: 0, c: 2}])
  })

  it('рисует сгруппированные столбцы, линии и легенду', () => {
    const data = chartDataFromRange(s, range, read)
    const bar = renderChartSvg('bar', data)
    expect(count(bar, 'rect')).toBe(6 + 2) // 6 столбцов + 2 значка легенды
    expect(bar).toContain('План')
    const line = renderChartSvg('line', data)
    expect(count(line, 'polyline')).toBe(2)
    // круговая — по первой серии
    expect(count(renderChartSvg('pie', data), 'path')).toBe(3)
  })

  it('в xlsx — по серии на столбец, обратно — общий диапазон', () => {
    const lay = chartLayout(range, read)
    const data = chartDataFromRange(s, range, read)
    const xml = chartXml({
      type: 'line', title: 'T', sheetName: 'S', cat: lay.cat, labels: data.labels,
      series: lay.series.map((x, i) => ({val: x.val, name: x.name, values: data.series![i].values, seriesName: data.series![i].name}))
    })
    expect((xml.match(/<c:ser>/g) || []).length).toBe(2)
    expect(xml).toContain('<c:f>S!$C$2:$C$4</c:f>')
    expect(parseChartXml(xml)!.refs).toEqual(['S!$B$1', 'S!$A$2:$A$4', 'S!$B$2:$B$4', 'S!$C$1', 'S!$A$2:$A$4', 'S!$C$2:$C$4'])
  })
})

describe('графики: отрицательные, новые типы, вспомогательная ось', () => {
  it('шкала с нулём внутри и «круглыми» делениями', async () => {
    const {niceScale} = await import('@core/chart/render')
    expect(niceScale(-35, 120)).toEqual({lo: -50, hi: 150, step: 50})
    expect(niceScale(3, 7)).toEqual({lo: 0, hi: 8, step: 2})
    expect(niceScale(10, 20, false)).toEqual({lo: 10, hi: 20, step: 2.5})
  })

  it('отрицательный столбец уходит вниз от нуля и красится красным', () => {
    const svg = renderChartSvg('bar', {labels: ['A', 'B'], values: [10, -5]})
    const rects = [...svg.matchAll(/<rect x="[\d.]+" y="([\d.]+)" width="[\d.]+"\s+height="([\d.]+)" fill="([^"]+)"/g)]
    expect(rects).toHaveLength(2)
    const [pos, neg] = rects.map(m => ({y: +m[1], h: +m[2], fill: m[3]}))
    expect(neg.fill).toBe('#ff6b6b')
    // низ положительного = верх отрицательного = линия нуля
    expect(Math.abs(pos.y + pos.h - neg.y)).toBeLessThan(0.02)
  })

  it('с областями, точечная и кольцевая', () => {
    const data = {labels: ['1', '2', '3'], values: [3, 5, 4], xs: [1, 2, 3]}
    expect(count(renderChartSvg('area', data), 'polygon')).toBe(1)
    expect(count(renderChartSvg('scatter', data), 'circle')).toBe(3)
    const donut = renderChartSvg('doughnut', data)
    expect(count(donut, 'path')).toBe(3)
    expect(donut).toMatch(/A[\d.]+,[\d.]+ 0 [01] 0/) // внутренняя дуга кольца
  })

  it('вспомогательная ось: правые подписи, у гистограммы серия справа — линией', () => {
    const data = {labels: ['a', 'b'], values: [100, 200], series: [{name: 'Выручка', values: [100, 200]}, {name: 'Маржа', values: [0.1, 0.3]}]}
    const svg = renderChartSvg('bar', data, {secondary: [1]})
    expect(count(svg, 'polyline')).toBe(1)
    expect(svg.match(/text-anchor="start"/g)!.length).toBeGreaterThan(1)
    expect(svg).toContain('Маржа ↗')
  })

  it('xlsx: комбинированная диаграмма — вторая группа на правой оси, точечная с числовыми X', () => {
    const base = {title: '', sheetName: 'S', cat: {r1: 1, c1: 0, r2: 2, c2: 0}, labels: ['1', '2']}
    const series = [
      {val: {r1: 1, c1: 1, r2: 2, c2: 1}, name: null, values: [1, 2], seriesName: ''},
      {val: {r1: 1, c1: 2, r2: 2, c2: 2}, name: null, values: [3, 4], seriesName: ''}
    ]
    const combo = chartXml({...base, type: 'bar', series, secondary: [1]})
    expect(combo).toContain('<c:barChart>')
    expect(combo).toContain('<c:lineChart>')
    expect(combo).toContain('<c:axPos val="r"/>')
    expect(parseChartXml(combo)).toMatchObject({type: 'bar', secondary: [1]})
    const sc = chartXml({...base, type: 'scatter', series: series.slice(0, 1), xs: [1, 2]})
    expect(sc).toContain('<c:xVal><c:numRef>')
    expect(parseChartXml(sc)!.type).toBe('scatter')
  })
})

describe('автофильтр: первые 10, среднее, даты, цвет', () => {
  it('passesFilter с контекстом столбца', async () => {
    const {passesFilter} = await import('@core/format/filter')
    const ctx = {sorted: [1, 2, 3, 4, 5, 6, 7, 8, 9, 10], mean: 5.5}
    expect([10, 8, 7].map(v => passesFilter({top10: {top: true, percent: false, count: 3}}, '', v, ctx))).toEqual([true, true, false])
    expect([1, 2, 3].map(v => passesFilter({top10: {top: false, percent: true, count: 20}}, '', v, ctx))).toEqual([true, true, false])
    expect(passesFilter({dynamic: 'belowAverage'}, '', 5, ctx)).toBe(true)
    // 45658 = 02.01.2025
    expect(passesFilter({dates: [{y: 2025, m: 1}]}, '', 45658)).toBe(true)
    // отмечены «(Пустые)» и февраль: пустая проходит, январская дата — нет
    expect(passesFilter({dates: [{y: 2025, m: 2}], values: ['']}, '', null)).toBe(true)
    expect(passesFilter({dates: [{y: 2025, m: 2}], values: ['']}, '02.01.2025', 45658)).toBe(false)
    expect(passesFilter({color: {kind: 'fill', color: '#ffff00'}}, '', 1, {style: {fill: '#FFFF00', font: '#000000'}})).toBe(true)
    expect(passesFilter({color: {kind: 'fill', color: 'none'}}, '', 1, {style: {fill: 'none', font: '#000000'}})).toBe(true)
  })

  it('filterColumn в файле и обратно', async () => {
    const {filterColumnXml, parseFilterColumn} = await import('@core/format/filter')
    const cases = [
      {top10: {top: false, percent: true, count: 15}},
      {dynamic: 'aboveAverage' as const},
      {values: ['Юг', ''], dates: [{y: 2024}, {y: 2025, m: 3}, {y: 2025, m: 4, d: 9}]}
    ]
    for (const f of cases) {
      const x = filterColumnXml(2, f)
      expect(parseFilterColumn(x)).toEqual(f)
    }
    const col = filterColumnXml(0, {color: {kind: 'font', color: '#FF0000'}}, 7)
    expect(col).toBe('<filterColumn colId="0"><colorFilter dxfId="7" cellColor="0"/></filterColumn>')
    expect(parseFilterColumn(col, (id, kind) => (id === 7 && kind === 'font' ? '#FF0000' : undefined))).toEqual({color: {kind: 'font', color: '#FF0000'}})
  })
})

describe('спарклайны', () => {
  it('раскладка: по строке данных на ячейку, проверка размеров', async () => {
    const {sparklineCells, sparklineFits} = await import('@core/chart/sparkline')
    const g = {id: 's', type: 'line' as const, location: {r1: 1, c1: 6, r2: 3, c2: 6}, source: {range: {r1: 1, c1: 1, r2: 3, c2: 4}}, color: '#000000'}
    expect(sparklineCells(g).map(x => [x.r, x.c, x.data])).toEqual([
      [1, 6, {r1: 1, c1: 1, r2: 1, c2: 4}], [2, 6, {r1: 2, c1: 1, r2: 2, c2: 4}], [3, 6, {r1: 3, c1: 1, r2: 3, c2: 4}]
    ])
    expect(sparklineFits({r1: 0, c1: 5, r2: 2, c2: 5}, {r1: 0, c1: 0, r2: 2, c2: 3})).toBe(true)
    expect(sparklineFits({r1: 0, c1: 5, r2: 3, c2: 5}, {r1: 0, c1: 0, r2: 2, c2: 2})).toBe(false)
    expect(sparklineFits({r1: 0, c1: 5, r2: 1, c2: 6}, {r1: 0, c1: 0, r2: 1, c2: 1})).toBe(false)
  })

  it('SVG: линия с разрывом на пустом, столбцы с отрицательными, выигрыш/проигрыш', async () => {
    const {sparklineSvg} = await import('@core/chart/sparkline')
    expect(count(sparklineSvg({type: 'line', color: '#111111'}, [1, 2, null, 4, 5]), 'polyline')).toBe(2)
    const col = sparklineSvg({type: 'column', color: '#111111', negativeColor: '#D00000'}, [3, -2, 5])
    expect(count(col, 'rect')).toBe(3)
    expect(col).toContain('#D00000')
    expect(count(sparklineSvg({type: 'winloss', color: '#111111'}, [1, 0, -4]), 'rect')).toBe(2)
    expect(sparklineSvg({type: 'line', color: '#000'}, [null, null])).toBe('')
  })
})
