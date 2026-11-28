import {describe, expect, it} from 'vitest'
import {createEvaluator} from '@core/formula/evaluator'
import type {NameLike} from '@core/formula/evaluator'
import {FormulaError} from '@core/formula/values'
import {
  dropSheetInFormula,
  quoteSheetName,
  renameSheetInFormula,
  shiftFormula,
  translateFormula
} from '@core/formula/refShift'

function book(data: Record<string, string>, names: NameLike[] = [], extra: Record<string, string> = {}) {
  return createEvaluator([
    {name: 'Лист1', dataState: data},
    {name: 'Data 2', dataState: extra}
  ], names)
}

const text = (v: unknown) => (v instanceof FormulaError ? v.text : v)

describe('разлив динамических массивов', () => {
  it('SEQUENCE разливается вниз', () => {
    const ev = book({'0:0': '=SEQUENCE(3)'})
    expect(ev.cell(0, 0, 0)).toBe(1)
    expect(ev.cell(0, 1, 0)).toBe(2)
    expect(ev.cell(0, 2, 0)).toBe(3)
    expect(ev.cell(0, 3, 0)).toBe(null)
    expect(ev.spillRangeOf(0, 0, 0)).toEqual({r1: 0, c1: 0, r2: 2, c2: 0})
    expect(ev.spillAnchorOf(0, 2, 0)).toEqual({row: 0, col: 0})
  })

  it('ячейки разлива видны другим формулам, в том числе раньше якоря', () => {
    // B1 читает A3 до того, как кто-то посчитал A1
    const ev = book({'0:1': '=A3*10', '0:0': '=SEQUENCE(3;1;5)'})
    expect(ev.cell(0, 0, 1)).toBe(70)
  })

  it('занятая ячейка на пути -> #SPILL!', () => {
    const ev = book({'0:0': '=SEQUENCE(3)', '2:0': 'x'})
    expect(text(ev.cell(0, 0, 0))).toBe('#SPILL!')
    expect(ev.cell(0, 1, 0)).toBe(null)
  })

  it('диапазон разливается, пустые становятся 0', () => {
    const ev = book({'0:0': '1', '2:0': '3', '0:2': '=A1:A3*2'})
    expect(ev.cell(0, 0, 2)).toBe(2)
    expect(ev.cell(0, 1, 2)).toBe(0)
    expect(ev.cell(0, 2, 2)).toBe(6)
  })

  it('A1# ссылается на весь разлив', () => {
    const ev = book({'0:0': '=SEQUENCE(4)', '0:2': '=SUM(A1#)', '0:3': '=ROWS(A1#)'})
    expect(ev.cell(0, 0, 2)).toBe(10)
    expect(ev.cell(0, 0, 3)).toBe(4)
  })

  it('A1# без разлива -> #REF!', () => {
    const ev = book({'0:0': '5', '0:1': '=SUM(A1#)'})
    expect(text(ev.cell(0, 0, 1))).toBe('#REF!')
  })

  it('@ — неявное пересечение со строкой формулы', () => {
    const ev = book({'0:0': '10', '1:0': '20', '2:0': '30', '1:1': '=@A1:A3'})
    expect(ev.cell(0, 1, 1)).toBe(20)
    expect(ev.cell(0, 2, 1)).toBe(null) // не разлилось
  })

  it('SUM по диапазону не разливается', () => {
    const ev = book({'0:0': '1', '1:0': '2', '0:1': '=SUM(A1:A2)'})
    expect(ev.cell(0, 0, 1)).toBe(3)
    expect(ev.spillRangeOf(0, 0, 1)).toBe(null)
  })

  it('UNIQUE по строкам, SORTBY, VSTACK, TAKE, TEXTSPLIT', () => {
    const ev = book({
      '0:0': 'a', '0:1': '1',
      '1:0': 'b', '1:1': '2',
      '2:0': 'a', '2:1': '1',
      '0:3': '=UNIQUE(A1:B3)',
      '0:6': '=SORTBY(A1:A3;B1:B3;-1)',
      '0:8': '=VSTACK({1;2};{3})',
      '0:10': '=TAKE(SEQUENCE(5);-2)',
      '0:12': '=TEXTSPLIT("x,y;z,w";",";";")'
    })
    expect([ev.cell(0, 0, 3), ev.cell(0, 0, 4), ev.cell(0, 1, 3), ev.cell(0, 2, 3)]).toEqual(['a', 1, 'b', null])
    expect([ev.cell(0, 0, 6), ev.cell(0, 1, 6), ev.cell(0, 2, 6)]).toEqual(['b', 'a', 'a'])
    expect([ev.cell(0, 0, 8), ev.cell(0, 1, 8), ev.cell(0, 2, 8)]).toEqual([1, 2, 3])
    expect([ev.cell(0, 0, 10), ev.cell(0, 1, 10)]).toEqual([4, 5])
    expect([ev.cell(0, 0, 12), ev.cell(0, 0, 13), ev.cell(0, 1, 12), ev.cell(0, 1, 13)]).toEqual(['x', 'y', 'z', 'w'])
  })

  it('_xlfn.ANCHORARRAY и _xlfn.SINGLE из файлов Excel', () => {
    const ev = book({'0:0': '=_xlfn.SEQUENCE(3)', '0:1': '=SUM(_xlfn.ANCHORARRAY(A1))', '0:2': '=_xlfn._xlws.SORT({3;1;2})'})
    expect(ev.cell(0, 0, 1)).toBe(6)
    expect(ev.cell(0, 0, 2)).toBe(1)
  })
})

describe('именованные диапазоны', () => {
  const names = [
    {name: 'Ставка', ref: '0.2'},
    {name: 'Цены', ref: 'Лист1!$A$1:$A$3'},
    {name: 'Итог', ref: 'SUM(Цены)*(1+Ставка)'},
    {name: 'Петля', ref: 'Петля+1'}
  ]
  const ev = book({'0:0': '10', '1:0': '20', '2:0': '30', '0:1': '=SUM(Цены)', '1:1': '=Итог', '2:1': '=ставка*100', '3:1': '=Петля', '4:1': '=Нет'}, names)
  it('константа, диапазон и формула', () => {
    expect(ev.cell(0, 0, 1)).toBe(60)
    expect(ev.cell(0, 1, 1)).toBeCloseTo(72)
    expect(ev.cell(0, 2, 1)).toBe(20)
  })
  it('циклическое имя и неизвестное имя', () => {
    expect(text(ev.cell(0, 3, 1))).toBe('#CIRC!')
    expect(text(ev.cell(0, 4, 1))).toBe('#NAME?')
  })
})

describe('сдвиг ссылок с учётом листов', () => {
  it('ссылки на изменяемый лист с другого листа', () => {
    const scope = {own: false, sheet: 'Лист1'}
    expect(shiftFormula('=Лист1!A5+A5', 'row', 'insert', 2, scope)).toBe('=Лист1!A6+A5')
    expect(shiftFormula("='Data 2'!B3+Лист1!B3", 'col', 'delete', 1, {own: false, sheet: 'Data 2'}))
        .toBe("='Data 2'!#REF!+Лист1!B3")
    expect(shiftFormula('=SUM(лист1!A1:A10)', 'row', 'delete', 0, scope, 3)).toBe('=SUM(лист1!A1:A7)')
  })

  it('на своём листе: без префикса и с собственным префиксом', () => {
    const scope = {own: true, sheet: 'Лист1'}
    expect(shiftFormula('=A5+Лист1!A5+Другой!A5', 'row', 'insert', 0, scope)).toBe('=A6+Лист1!A6+Другой!A5')
  })

  it('целые столбцы и строки', () => {
    expect(shiftFormula('=SUM(B:B)+SUM(2:3)', 'col', 'insert', 0)).toBe('=SUM(C:C)+SUM(2:3)')
    expect(shiftFormula('=SUM(B:B)+SUM(2:3)', 'row', 'delete', 1)).toBe('=SUM(B:B)+SUM(2:2)')
    expect(shiftFormula('=SUM(B:B)', 'col', 'delete', 1)).toBe('=SUM(#REF!)')
  })

  it('не трогает функции, строки и числа', () => {
    expect(shiftFormula('=LOG10(A1)&"A1"+1E5', 'row', 'insert', 0)).toBe('=LOG10(A2)&"A1"+1E5')
  })

  it('копирование двигает и ссылки на другие листы', () => {
    expect(translateFormula("='Data 2'!A1+Лист1!$B$2+C3", 1, 1)).toBe("='Data 2'!B2+Лист1!$B$2+D4")
    expect(translateFormula('=SUM(A:A)', 0, 2)).toBe('=SUM(C:C)')
  })

  it('переименование и удаление листа', () => {
    expect(renameSheetInFormula('=Лист1!A1+лист1!B2:C3+A1', 'Лист1', 'Мой лист'))
        .toBe("='Мой лист'!A1+'Мой лист'!B2:C3+A1")
    expect(dropSheetInFormula("='Data 2'!A1+1", 'Data 2')).toBe('=#REF!+1')
    expect(quoteSheetName('Итоги')).toBe('Итоги')
    expect(quoteSheetName('A1')).toBe("'A1'")
    expect(quoteSheetName("O'Neil 2")).toBe("'O''Neil 2'")
  })
})
