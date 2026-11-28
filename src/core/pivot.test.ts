import {describe, expect, it} from 'vitest'
import {buildPivot, pivotOutput} from '@core/pivot'
import {emptySheet} from '@/redux/initialState'
import {rootReducer} from '@/redux/rootReducer'
import * as A from '@/redux/actions'
import {SheetDisplay} from '@core/format/display'
import type {AppState, PivotTable} from '@/redux/types'

const data: Record<string, string> = {
  '0:0': 'Регион', '0:1': 'Товар', '0:2': 'Квартал', '0:3': 'Сумма',
  '1:0': 'Север', '1:1': 'Чай', '1:2': 'Q1', '1:3': '10',
  '2:0': 'Север', '2:1': 'Кофе', '2:2': 'Q2', '2:3': '20',
  '3:0': 'Юг', '3:1': 'Чай', '3:2': 'Q1', '3:3': '5',
  '4:0': 'Север', '4:1': 'Чай', '4:2': 'Q2', '4:3': '7',
  '5:0': 'Юг', '5:1': 'Кофе', '5:2': 'Q1', '5:3': '30'
}
const sheet = {...emptySheet('Данные'), dataState: data}
const display = new SheetDisplay([sheet])
const read = (r: number, c: number) => display.cell(0, r, c)
const labels = {
  total: 'Итог', grand: 'Общий итог', blank: '(пусто)',
  caption: (agg: string, f: string) => `${agg}:${f}`
}
const range = {r1: 0, c1: 0, r2: 5, c2: 3}
const vals = (grid: ReturnType<typeof buildPivot>) => grid.map(line => line.map(c => c.v))

describe('сводная таблица', () => {
  it('одно поле строк, сумма и количество', () => {
    const g = buildPivot({source: {sheet: 'Данные', range}, rows: [0], cols: [], values: [{field: 3, agg: 'sum'}, {field: 3, agg: 'count'}]}, read, labels)
    expect(vals(g)).toEqual([
      [null, 'Values', null],
      ['Регион', 'sum:Сумма', 'count:Сумма'],
      ['Север', 37, 3],
      ['Юг', 35, 2],
      ['Общий итог', 72, 5]
    ])
  })

  it('два поля строк: промежуточные итоги, подпись группы только в первой строке', () => {
    const g = buildPivot({source: {sheet: 'Данные', range}, rows: [0, 1], cols: [], values: [{field: 3, agg: 'sum'}]}, read, labels)
    expect(vals(g)).toEqual([
      ['Регион', 'Товар', 'sum:Сумма'],
      ['Север', 'Кофе', 20],
      [null, 'Чай', 17],
      ['Север Итог', null, 37],
      ['Юг', 'Кофе', 30],
      [null, 'Чай', 5],
      ['Юг Итог', null, 35],
      ['Общий итог', null, 72]
    ])
  })

  it('поле столбцов и общий итог по столбцам, пустые пересечения', () => {
    const g = buildPivot({source: {sheet: 'Данные', range}, rows: [1], cols: [2], values: [{field: 3, agg: 'sum'}]}, read, labels)
    expect(vals(g)).toEqual([
      ['sum:Сумма', 'Квартал', null, null],
      ['Товар', 'Q1', 'Q2', 'Общий итог'],
      ['Кофе', 30, 20, 50],
      ['Чай', 15, 7, 22],
      ['Общий итог', 45, 27, 72]
    ])
  })

  it('среднее, мин, макс и фильтр отчёта', () => {
    const g = buildPivot({
      source: {sheet: 'Данные', range}, rows: [0], cols: [],
      values: [{field: 3, agg: 'average'}, {field: 3, agg: 'min'}, {field: 3, agg: 'max'}],
      filters: [{field: 1, values: ['Чай']}]
    }, read, labels)
    expect(vals(g)).toEqual([
      ['Товар', 'Чай'],
      [],
      [null, 'Values', null, null],
      ['Регион', 'average:Сумма', 'min:Сумма', 'max:Сумма'],
      ['Север', 8.5, 7, 10],
      ['Юг', 5, 5, 5],
      ['Общий итог', 22 / 3, 5, 10]
    ])
  })

  it('вывод в лист, обновление стирает прошлую область', () => {
    const grid = buildPivot({source: {sheet: 'Данные', range}, rows: [0, 1], cols: [], values: [{field: 3, agg: 'sum'}]}, read, labels)
    const out = pivotOutput(grid, {r: 0, c: 6}, () => '#,##0')
    expect(out.area).toEqual({r1: 0, c1: 6, r2: 7, c2: 8})
    expect(out.cells['1:8']).toBe('20')
    expect(out.styles['1:8'].numFmt).toBe('#,##0')
    expect(out.styles['0:6'].fontWeight).toBe('bold')
    const pivot: PivotTable = {id: 'p', name: 'P', source: {sheet: 'Данные', range}, at: {r: 0, c: 6}, rows: [0, 1], cols: [], values: [{field: 3, agg: 'sum'}], area: out.area}
    let state: AppState = {title: 'T', openedDate: '', currentText: '', currentStyles: {}, activeSheet: 0, sheets: [sheet]}
    state = rootReducer(state, A.upsertPivot(0, pivot, out.cells, out.styles))
    expect(state.sheets[0].dataState['7:6']).toBe('Общий итог')
    // меньшая сводная: хвост прошлой стёрт
    const small = buildPivot({source: {sheet: 'Данные', range}, rows: [0], cols: [], values: [{field: 3, agg: 'sum'}]}, read, labels)
    const o2 = pivotOutput(small, {r: 0, c: 6}, () => undefined)
    state = rootReducer(state, A.upsertPivot(0, {...pivot, rows: [0], area: o2.area}, o2.cells, o2.styles))
    expect(state.sheets[0].dataState['7:6']).toBeUndefined()
    expect(state.sheets[0].dataState['3:6']).toBe('Общий итог')
    expect(state.sheets[0].pivots).toHaveLength(1)
    state = rootReducer(state, A.removePivot(0, 'p'))
    expect(state.sheets[0].dataState['3:6']).toBeUndefined()
    expect(state.sheets[0].dataState['1:3']).toBe('10')
  })
})
