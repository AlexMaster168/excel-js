import {describe, expect, it} from 'vitest'
import {emptySheet} from '@/redux/initialState'
import {rootReducer, isValidName} from '@/redux/rootReducer'
import * as A from '@/redux/actions'
import type {AppState, SheetState} from '@/redux/types'
import {SheetDisplay} from '@core/format/display'
import {CondFormatter, mixColor} from '@core/format/condFormat'
import {checkValue, findValidation, listItems} from '@core/format/validation'
import {columnValues, hiddenByFilter} from '@core/format/filter'
import {subtractRange} from '@/redux/sheetOps'

function sheet(name: string, data: Record<string, string> = {}): SheetState {
  const s = emptySheet(name)
  s.dataState = data
  return s
}

function book(...sheets: SheetState[]): AppState {
  return {title: 't', openedDate: '', currentText: '', currentStyles: {}, activeSheet: 0, sheets}
}

const all = {r1: 0, c1: 0, r2: 9, c2: 0}

describe('книга: ссылки между листами и имена', () => {
  it('вставка строк на листе двигает ссылки с других листов и имена', () => {
    let st = book(sheet('Данные', {'4:0': '5'}), sheet('Итоги', {'0:0': '=Данные!A5*2', '1:0': '=A5'}))
    st = rootReducer(st, A.setNames([{name: 'Цена', ref: 'Данные!$A$5'}]))
    st = rootReducer(st, A.tableInsert({axis: 'row', index: 0, count: 2}))
    expect(st.sheets[1].dataState['0:0']).toBe('=Данные!A7*2')
    expect(st.sheets[1].dataState['1:0']).toBe('=A5')
    expect(st.names![0].ref).toBe('Данные!$A$7')
  })

  it('удаление столбца на чужом листе -> #REF!', () => {
    let st = book(sheet('A1x'), sheet('B', {'0:0': '=A1x!B1+A1x!C1'}))
    st = rootReducer(st, A.tableDelete({axis: 'col', index: 1}))
    expect(st.sheets[1].dataState['0:0']).toBe('=A1x!#REF!+A1x!B1')
  })

  it('переименование и удаление листа переписывают формулы', () => {
    let st = book(sheet('Лист1', {'0:0': '1'}), sheet('Лист2', {'0:0': '=Лист1!A1+1'}))
    st = rootReducer(st, A.renameSheet({index: 0, name: 'Продажи 2024'}))
    expect(st.sheets[1].dataState['0:0']).toBe("='Продажи 2024'!A1+1")
    st = rootReducer(st, A.deleteSheet(0))
    expect(st.sheets[0].dataState['0:0']).toBe('=#REF!+1')
  })

  it('имена: валидация и дубликаты', () => {
    expect(isValidName('Ставка_НДС')).toBe(true)
    expect(isValidName('A1')).toBe(false)
    expect(isValidName('1abc')).toBe(false)
    let st = book(sheet('S'))
    st = rootReducer(st, A.setNames([{name: 'x', ref: '1'}, {name: 'X', ref: '2'}, {name: 'B2', ref: '3'}]))
    expect(st.names).toEqual([{name: 'x', ref: '1'}])
  })
})

describe('примечания, проверка, правила и фильтр в редьюсере', () => {
  it('примечания едут при вставке строк и сортировке', () => {
    let st = book(sheet('S', {'0:0': 'b', '1:0': 'a'}))
    st = rootReducer(st, A.setComment({id: '0:0', text: 'про b'}))
    st = rootReducer(st, A.tableInsert({axis: 'row', index: 0}))
    expect(st.sheets[0].comments).toEqual({'1:0': 'про b'})
    st = rootReducer(st, A.sortRange({range: {r1: 1, c1: 0, r2: 2, c2: 0}, col: 0, asc: true, header: false}))
    expect(st.sheets[0].comments).toEqual({'2:0': 'про b'})
    st = rootReducer(st, A.setComment({id: '2:0', text: ''}))
    expect(st.sheets[0].comments).toEqual({})
  })

  it('проверка данных заменяет пересечение, правила режутся при очистке', () => {
    let st = book(sheet('S'))
    st = rootReducer(st, A.setValidation({range: {r1: 0, c1: 0, r2: 9, c2: 0}, rule: {type: 'whole', operator: 'greaterThan', formula1: '0'}}))
    st = rootReducer(st, A.setValidation({range: {r1: 3, c1: 0, r2: 4, c2: 0}, rule: {type: 'list', formula1: 'да,нет'}}))
    const v = st.sheets[0].validations!
    expect(v.map(x => [x.type, x.range.r1, x.range.r2])).toEqual([['whole', 0, 2], ['whole', 5, 9], ['list', 3, 4]])
    expect(findValidation(st.sheets[0], 4, 0)?.type).toBe('list')
    st = rootReducer(st, A.addCondFormat(all, {type: 'dataBar', color: '#638EC6'}))
    st = rootReducer(st, A.clearRange({range: {r1: 0, c1: 0, r2: 4, c2: 0}, what: 'formats'}))
    expect(st.sheets[0].condFormats!.map(c => c.range)).toEqual([{r1: 5, c1: 0, r2: 9, c2: 0}])
    st = rootReducer(st, A.tableDelete({axis: 'row', index: 0, count: 6}))
    expect(st.sheets[0].condFormats!.map(c => c.range)).toEqual([{r1: 0, c1: 0, r2: 3, c2: 0}])
  })

  it('фильтр скрывает строки и показывает их при снятии', () => {
    let st = book(sheet('S'))
    st = rootReducer(st, A.setAutoFilter({r1: 0, c1: 0, r2: 5, c2: 1}))
    st = rootReducer(st, A.applyFilter({columns: {0: {values: ['x']}}, hidden: [2, 4, 9]}))
    expect(st.sheets[0].hiddenRows).toEqual({2: true, 4: true})
    st = rootReducer(st, A.tableInsert({axis: 'row', index: 3}))
    expect(st.sheets[0].hiddenRows).toEqual({2: true, 5: true})
    expect(st.sheets[0].autoFilter!.range.r2).toBe(6)
    st = rootReducer(st, A.setAutoFilter(null))
    expect(st.sheets[0].hiddenRows).toEqual({})
    expect(st.sheets[0].autoFilter).toBeUndefined()
  })

  it('скрытие строк вручную, но не всех', () => {
    let st = book(sheet('S'))
    st = rootReducer(st, A.hideLines({axis: 'col', from: 1, to: 2, hidden: true}))
    expect(st.sheets[0].hiddenCols).toEqual({1: true, 2: true})
    st = rootReducer(st, A.hideLines({axis: 'col', from: 0, to: 1, hidden: false}))
    expect(st.sheets[0].hiddenCols).toEqual({2: true})
    st = rootReducer(st, A.hideLines({axis: 'row', from: 0, to: 10000, hidden: true}))
    expect(st.sheets[0].hiddenRows).toBeUndefined()
  })

  it('subtractRange', () => {
    expect(subtractRange({r1: 0, c1: 0, r2: 2, c2: 2}, {r1: 1, c1: 1, r2: 1, c2: 1})).toHaveLength(4)
    expect(subtractRange({r1: 0, c1: 0, r2: 2, c2: 2}, {r1: 0, c1: 0, r2: 5, c2: 5})).toEqual([])
  })
})

describe('условное форматирование', () => {
  const s = sheet('S', {'0:0': '10', '1:0': '50', '2:0': '30', '3:0': '50', '4:0': 'abc', '0:1': '=A1>20'})
  const red = {backgroundColor: '#FFC7CE', color: '#9C0006'}
  const run = (rules: SheetState['condFormats']) => {
    const sh = {...s, condFormats: rules}
    const d = new SheetDisplay([sh])
    return new CondFormatter(sh, 0, d)
  }
  const rg = {r1: 0, c1: 0, r2: 4, c2: 0}

  it('больше чем, между, текст, пустые', () => {
    const f = run([{id: 'a', range: rg, rule: {type: 'cellIs', operator: 'greaterThan', formula1: '20', style: red}}])
    // как в Excel: текст в сравнениях «больше» любого числа
    expect([0, 1, 2, 4].map(r => !!f.cell(r, 0)?.style)).toEqual([false, true, true, true])
    const g = run([{id: 'b', range: rg, rule: {type: 'cellIs', operator: 'between', formula1: '30', formula2: '=$A$2', style: red}}])
    expect([0, 1, 2].map(r => !!g.cell(r, 0)?.style)).toEqual([false, true, true])
    const h = run([{id: 'c', range: rg, rule: {type: 'containsText', operator: 'containsText', text: 'B', style: red}}])
    expect(!!h.cell(4, 0)?.style).toBe(true)
  })

  it('топ, среднее, дубликаты, формула', () => {
    const top = run([{id: 't', range: rg, rule: {type: 'top10', rank: 1, style: red}}])
    expect([1, 3, 2].map(r => !!top.cell(r, 0))).toEqual([true, true, false])
    const avg = run([{id: 'v', range: rg, rule: {type: 'aboveAverage', style: red}}])
    expect([0, 2, 1].map(r => !!avg.cell(r, 0))).toEqual([false, false, true]) // среднее 35
    const dup = run([{id: 'd', range: rg, rule: {type: 'duplicateValues', style: red}}])
    expect([1, 2].map(r => !!dup.cell(r, 0))).toEqual([true, false])
    const ex = run([{id: 'e', range: rg, rule: {type: 'expression', formula: '=MOD(A1;20)=10', style: red}}])
    expect([0, 1, 2].map(r => !!ex.cell(r, 0))).toEqual([true, true, true])
  })

  it('цветовая шкала и гистограмма, приоритет правил', () => {
    const f = run([
      {id: 'h', range: rg, rule: {type: 'cellIs', operator: 'equal', formula1: '10', style: {backgroundColor: '#000000'}}},
      {id: 's', range: rg, rule: {type: 'colorScale', colors: ['#FF0000', '#00FF00']}},
      {id: 'b', range: rg, rule: {type: 'dataBar', color: '#0000FF'}}
    ])
    expect(f.cell(0, 0)?.style?.backgroundColor).toBe('#000000')
    expect(f.cell(1, 0)?.style?.backgroundColor).toBe('#00ff00')
    expect(f.cell(2, 0)?.style?.backgroundColor).toBe(mixColor('#FF0000', '#00FF00', 0.5))
    expect(f.cell(1, 0)?.bar?.pct).toBe(1)
    expect(f.cell(2, 0)?.bar?.pct).toBeCloseTo(0.6)
    expect(f.cell(4, 0)?.bar).toBeUndefined()
  })
})

describe('проверка данных', () => {
  const s = sheet('S', {'0:2': 'Да', '1:2': 'Нет', '2:2': '5'})
  const d = new SheetDisplay([s])
  const rg = {r1: 0, c1: 0, r2: 9, c2: 0}
  it('список из текста и диапазона', () => {
    const v = {id: 'v', range: rg, type: 'list' as const, formula1: '=$C$1:$C$3'}
    expect(listItems(v, d, 0)).toEqual(['Да', 'Нет', '5'])
    expect(checkValue(v, 'да', d, 0, 0, 0)).toBe(true)
    expect(checkValue(v, '5', d, 0, 0, 0)).toBe(true)
    expect(checkValue(v, 'может', d, 0, 0, 0)).toBe(false)
    expect(listItems({...v, formula1: 'один, два ,три'}, d, 0)).toEqual(['один', 'два', 'три'])
  })
  it('целое между, длина текста, дата, своя формула', () => {
    const whole = {id: 'w', range: rg, type: 'whole' as const, operator: 'between' as const, formula1: '1', formula2: '10'}
    expect(['5', '5.5', '11', 'abc', ''].map(x => checkValue(whole, x, d, 0, 0, 0))).toEqual([true, false, false, false, true])
    const len = {id: 'l', range: rg, type: 'textLength' as const, operator: 'lessThanOrEqual' as const, formula1: '3'}
    expect(['abc', 'abcd'].map(x => checkValue(len, x, d, 0, 0, 0))).toEqual([true, false])
    const date = {id: 'd', range: rg, type: 'date' as const, operator: 'greaterThan' as const, formula1: '01.01.2024'}
    expect(['15.03.2024', '01.01.2020', 'завтра'].map(x => checkValue(date, x, d, 0, 0, 0))).toEqual([true, false, false])
    const custom = {id: 'c', range: rg, type: 'custom' as const, formula1: '=ISEVEN(A1)', allowBlank: false}
    expect(['4', '3', ''].map(x => checkValue(custom, x, d, 0, 0, 0))).toEqual([true, false, false])
  })
})

describe('автофильтр', () => {
  const s = sheet('S', {'0:0': 'Город', '1:0': 'Киев', '2:0': 'Львов', '3:0': 'Киев', '4:0': '7', '0:1': 'N', '1:1': '1', '2:1': '2', '3:1': '3'})
  const d = new SheetDisplay([s])
  const rg = {r1: 0, c1: 0, r2: 5, c2: 1}
  it('уникальные значения: числа, текст, пустые в конце', () => {
    expect(columnValues(d, 0, rg, 0).map(v => [v.text, v.count])).toEqual([['7', 1], ['Киев', 2], ['Львов', 1], ['', 1]])
  })
  it('скрытые строки по нескольким столбцам', () => {
    expect(hiddenByFilter(d, 0, rg, {0: {values: ['Киев']}})).toEqual([2, 4, 5])
    expect(hiddenByFilter(d, 0, rg, {0: {values: ['Киев']}, 1: {values: ['3']}})).toEqual([1, 2, 4, 5])
  })
})
