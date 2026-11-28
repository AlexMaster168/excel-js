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
