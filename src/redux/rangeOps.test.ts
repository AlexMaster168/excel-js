import {describe, expect, it} from 'vitest'
import {emptySheet} from '@/redux/initialState'
import {applyBorders, autofill, clearRange, currentRegion, guessHeader, registerSeriesList, seriesValues, sortRange} from '@/redux/rangeOps'

function sheet(data: Record<string, string>) {
  const s = emptySheet('S')
  s.dataState = data
  return s
}

describe('ряды автозаполнения', () => {
  it('числа, даты, «Текст N», списки', () => {
    expect(seriesValues(['1', '3'], 3)).toEqual(['5', '7', '9'])
    expect(seriesValues(['0.1', '0.2'], 2)).toEqual(['0.3', '0.4'])
    expect(seriesValues(['31.01.2024'], 2)).toEqual(['01.02.2024', '02.02.2024'])
    expect(seriesValues(['Квартал 1'], 2)).toEqual(['Квартал 2', 'Квартал 3'])
    expect(seriesValues(['A-007'], 1)).toEqual(['A-008'])
    expect(seriesValues(['x', 'y'], 3)).toEqual(['x', 'y', 'x'])
    registerSeriesList(['пн', 'вт', 'ср', 'чт', 'пт', 'сб', 'вс'])
    expect(seriesValues(['Сб'], 3)).toEqual(['Вс', 'Пн', 'Вт'])
  })

  it('маркер заполнения вниз сдвигает формулы и копирует стили', () => {
    const s = sheet({'0:0': '1', '1:0': '2', '0:1': '=A1*2'})
    s.stylesState = {'0:1': {fontWeight: 'bold'}}
    const a = autofill(s, {r1: 0, c1: 0, r2: 1, c2: 0}, {r1: 0, c1: 0, r2: 4, c2: 0})
    expect([a.dataState['2:0'], a.dataState['3:0'], a.dataState['4:0']]).toEqual(['3', '4', '5'])
    const b = autofill(s, {r1: 0, c1: 1, r2: 0, c2: 1}, {r1: 0, c1: 1, r2: 2, c2: 1})
    expect(b.dataState['2:1']).toBe('=A3*2')
    expect(b.stylesState['2:1']).toEqual({fontWeight: 'bold'})
  })

  it('заполнение вверх и вправо', () => {
    const s = sheet({'3:0': '10', '4:0': '20'})
    const up = autofill(s, {r1: 3, c1: 0, r2: 4, c2: 0}, {r1: 1, c1: 0, r2: 4, c2: 0})
    expect([up.dataState['1:0'], up.dataState['2:0']]).toEqual(['-10', '0'])
    const right = autofill(sheet({'0:0': 'Янв'}), {r1: 0, c1: 0, r2: 0, c2: 0}, {r1: 0, c1: 0, r2: 0, c2: 2})
    expect(right.dataState['0:2']).toBe('Янв')
  })
})

describe('сортировка', () => {
  it('по столбцу с шапкой, пустые в конце, формулы едут со строкой', () => {
    const s = sheet({
      '0:0': 'Имя', '0:1': 'Балл',
      '1:0': 'Вера', '1:1': '7',
      '2:0': 'Аня', '2:1': '',
      '3:0': 'Борис', '3:1': '9',
      '1:2': '=B2*2'
    })
    delete s.dataState['2:1']
    const r = {r1: 0, c1: 0, r2: 3, c2: 2}
    expect(guessHeader(s, r)).toBe(true)
    const out = sortRange(s, r, 1, false, true)
    expect([out.dataState['1:0'], out.dataState['2:0'], out.dataState['3:0']]).toEqual(['Борис', 'Вера', 'Аня'])
    expect(out.dataState['2:2']).toBe('=B3*2')
  })
})

describe('диапазоны', () => {
  it('текущая область и очистка', () => {
    const s = sheet({'1:1': 'a', '1:2': 'b', '2:1': 'c', '5:5': 'far'})
    expect(currentRegion(s, 1, 1)).toEqual({r1: 1, c1: 1, r2: 2, c2: 2})
    s.stylesState = {'1:1': {fontWeight: 'bold'}}
    const cleared = clearRange(s, {r1: 1, c1: 1, r2: 1, c2: 2}, 'contents')
    expect(cleared.dataState).toEqual({'2:1': 'c', '5:5': 'far'})
    expect(cleared.stylesState['1:1']).toEqual({fontWeight: 'bold'})
  })

  it('рамки: внешние и все', () => {
    const s = applyBorders(sheet({}), {r1: 0, c1: 0, r2: 1, c2: 1}, 'outer')
    expect(s.stylesState['0:0'].border).toEqual({top: {style: 'thin', color: '#000000'}, left: {style: 'thin', color: '#000000'}})
    expect(s.stylesState['1:1'].border).toEqual({bottom: {style: 'thin', color: '#000000'}, right: {style: 'thin', color: '#000000'}})
    const none = applyBorders(s, {r1: 0, c1: 0, r2: 1, c2: 1}, 'none')
    expect(none.stylesState).toEqual({})
  })
})
