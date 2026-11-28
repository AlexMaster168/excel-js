// Раскладки сводной, сверенные с настоящим Excel (табличная форма): каждая сетка
// ниже — дамп TableRange1 сводной, построенной в Excel на тех же данных.
import {describe, expect, it} from 'vitest'
import {buildPivot, pivotItems} from '@core/pivot'
import {emptySheet} from '@/redux/initialState'
import {SheetDisplay} from '@core/format/display'
import type {PivotTable} from '@/redux/types'

const rows = [
  ['Region', 'Product', 'Size', 'Date', 'Qty', 'Amount'],
  ['North', 'Tea', 'S', '45672', '3', '30'],
  ['South', 'Coffee', 'L', '45698', '2', '50'],
  ['North', 'Coffee', 'S', '45708', '1', '25'],
  ['South', 'Tea', 'L', '46027', '5', '40'],
  ['North', 'Tea', 'L', '46088', '2', '20'],
  ['South', 'Coffee', 'S', '45687', '4', '60']
]
const data: Record<string, string> = {}
rows.forEach((line, r) => line.forEach((v, c) => (data[`${r}:${c}`] = v)))
const display = new SheetDisplay([{...emptySheet('S'), dataState: data}])
const read = (r: number, c: number) => display.cell(0, r, c)
const MONTHS = ['Січ', 'Лют', 'Бер', 'Кві', 'Тра', 'Чер', 'Лип', 'Сер', 'Вер', 'Жов', 'Лис', 'Гру']
const labels = {
  total: 'Итог', grand: 'Общий итог', blank: '(пусто)', values: 'Значения',
  caption: (_agg: string, f: string) => `Сумма по полю ${f}`,
  unit: (by: string, f: string) => `${by === 'years' ? 'Годы' : by === 'quarters' ? 'Кварталы' : 'Месяцы'} (${f})`,
  month: (m: number) => MONTHS[m - 1],
  multiple: '(Несколько элементов)', all: '(Все)'
}
const source = {sheet: 'S', range: {r1: 0, c1: 0, r2: 6, c2: 5}}
const R = 0, P = 1, SZ = 2, D = 3, Q = 4, A = 5
type Def = Partial<Pick<PivotTable, 'rows' | 'cols' | 'values' | 'filters' | 'groups'>>
const S = (f: number) => ({field: f, agg: 'sum' as const})
// сетка как текст: пустые ячейки — '', хвост строки обрезаем, доли — как в Excel
const grid = (def: Def) => buildPivot({source, rows: [], cols: [], values: [S(A)], ...def}, read, labels)
  .map(line => {
    const t = line.map(c => c.v === null ? '' : c.pct && typeof c.v === 'number' ? (c.v * 100).toFixed(2) + '%' : String(c.v))
    while (t.length && t[t.length - 1] === '') t.pop()
    return t.join(' | ')
  })
const cap = (f: string) => `Сумма по полю ${f}`

describe('сводная как в Excel', () => {
  it('A: два поля столбцов', () => {
    expect(grid({rows: [R], cols: [P, SZ]})).toEqual([
      `${cap('Amount')} | Product | Size`,
      ' | Coffee |  | Coffee Итог | Tea |  | Tea Итог | Общий итог',
      'Region | L | S |  | L | S',
      'North |  | 25 | 25 | 20 | 30 | 50 | 75',
      'South | 50 | 60 | 110 | 40 |  | 40 | 150',
      'Общий итог | 50 | 85 | 135 | 60 | 30 | 90 | 225'
    ])
  })

  it('B: поле столбцов и два значения', () => {
    expect(grid({rows: [R], cols: [P], values: [S(A), S(Q)]})).toEqual([
      ' | Product | Значения',
      ` | Coffee |  | Tea |  | Итог ${cap('Amount')} | Итог ${cap('Qty')}`,
      `Region | ${cap('Amount')} | ${cap('Qty')} | ${cap('Amount')} | ${cap('Qty')}`,
      'North | 25 | 1 | 50 | 5 | 75 | 6',
      'South | 110 | 6 | 40 | 5 | 150 | 11',
      'Общий итог | 135 | 7 | 90 | 10 | 225 | 17'
    ])
  })

  it('C: два поля столбцов и два значения', () => {
    const am = cap('Amount')
    const qt = cap('Qty')
    expect(grid({rows: [R], cols: [P, SZ], values: [S(A), S(Q)]})).toEqual([
      ' | Product | Size | Значения',
      ` | Coffee |  |  |  | Coffee ${am} | Coffee ${qt} | Tea |  |  |  | Tea ${am} | Tea ${qt} | Итог ${am} | Итог ${qt}`,
      ' | L |  | S |  |  |  | L |  | S',
      `Region | ${am} | ${qt} | ${am} | ${qt} |  |  | ${am} | ${qt} | ${am} | ${qt}`,
      'North |  |  | 25 | 1 | 25 | 1 | 20 | 2 | 30 | 3 | 50 | 5 | 75 | 6',
      'South | 50 | 2 | 60 | 4 | 110 | 6 | 40 | 5 |  |  | 40 | 5 | 150 | 11',
      'Общий итог | 50 | 2 | 85 | 5 | 135 | 7 | 60 | 7 | 30 | 3 | 90 | 10 | 225 | 17'
    ])
  })

  it('D–F: доли от общего итога, итога столбца и строки', () => {
    expect(grid({rows: [R, P], values: [{...S(A), show: 'total'}]})).toEqual([
      `Region | Product | ${cap('Amount')}`,
      'North | Coffee | 11.11%',
      ' | Tea | 22.22%',
      'North Итог |  | 33.33%',
      'South | Coffee | 48.89%',
      ' | Tea | 17.78%',
      'South Итог |  | 66.67%',
      'Общий итог |  | 100.00%'
    ])
    expect(grid({rows: [R], cols: [P], values: [{...S(A), show: 'col'}]}).slice(2)).toEqual([
      'North | 18.52% | 55.56% | 33.33%',
      'South | 81.48% | 44.44% | 66.67%',
      'Общий итог | 100.00% | 100.00% | 100.00%'
    ])
    expect(grid({rows: [R], cols: [P], values: [{...S(A), show: 'row'}]}).slice(2)).toEqual([
      'North | 33.33% | 66.67% | 100.00%',
      'South | 73.33% | 26.67% | 100.00%',
      'Общий итог | 60.00% | 40.00% | 100.00%'
    ])
  })

  it('G, I, J, K, M: без полей строк', () => {
    expect(grid({cols: [P, SZ]})).toEqual([
      ' | Product | Size',
      ' | Coffee |  | Coffee Итог | Tea |  | Tea Итог | Общий итог',
      ' | L | S |  | L | S',
      `${cap('Amount')} | 50 | 85 | 135 | 60 | 30 | 90 | 225`
    ])
    expect(grid({cols: [P]})).toEqual([
      ' | Product',
      ' | Coffee | Tea | Общий итог',
      `${cap('Amount')} | 135 | 90 | 225`
    ])
    expect(grid({})).toEqual([cap('Amount'), '225'])
    expect(grid({values: [S(A), S(Q)]})).toEqual(['Значения', `${cap('Amount')} | ${cap('Qty')}`, '225 | 17'])
    expect(grid({cols: [P], values: [S(A), S(Q)]})).toEqual([
      'Product | Значения',
      `Coffee |  | Tea |  | Итог ${cap('Amount')} | Итог ${cap('Qty')}`,
      `${cap('Amount')} | ${cap('Qty')} | ${cap('Amount')} | ${cap('Qty')}`,
      '135 | 7 | 90 | 10 | 225 | 17'
    ])
  })

  it('H: группировка дат по годам и месяцам', () => {
    // поля групп идут после исходных: 6 — годы, 7 — месяцы
    expect(grid({rows: [6, 7], groups: [{field: D, by: 'years'}, {field: D, by: 'months'}]})).toEqual([
      `Годы (Date) | Месяцы (Date) | ${cap('Amount')}`,
      '2025 | Січ | 90',
      ' | Лют | 75',
      '2025 Итог |  | 165',
      '2026 | Січ | 40',
      ' | Бер | 20',
      '2026 Итог |  | 60',
      'Общий итог |  | 225'
    ])
  })

  it('L: фильтр отчёта над таблицей', () => {
    expect(grid({rows: [R], filters: [{field: SZ, values: ['S']}]})).toEqual([
      'Size | S',
      '',
      `Region | ${cap('Amount')}`,
      'North | 55',
      'South | 60',
      'Общий итог | 115'
    ])
    expect(grid({rows: [R], filters: [{field: SZ, values: []}]})[0]).toBe('Size | (Все)')
    expect(grid({rows: [R], filters: [{field: P, values: ['Tea', 'Coffee']}]})[0]).toBe('Product | (Несколько элементов)')
    expect(pivotItems({source, rows: [], cols: [], values: [], groups: [{field: D, by: 'months'}]}, read, labels, 6)).toEqual(['Січ', 'Лют', 'Бер'])
  })
})
