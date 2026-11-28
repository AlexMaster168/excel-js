import {describe, expect, it} from 'vitest'
import {createEvaluator} from '@core/formula/evaluator'
import type {NameLike} from '@core/formula/evaluator'
import {FUNCTIONS, LIFT_ALL, LIFT_SOME} from '@core/formula/functions'
import {FormulaError} from '@core/formula/values'

function book(data: Record<string, string>, names: NameLike[] = []) {
  return createEvaluator([{name: 'Лист1', dataState: data}], names)
}

const text = (v: unknown) => (v instanceof FormulaError ? v.text : v)
/** Выражение -> значение или текст ошибки (expression бросает ошибки). */
const calc = (ev: ReturnType<typeof book>, f: string) => {
  try {
    return text(ev.expression(f))
  } catch (e) {
    return text(e)
  }
}
/** Столбец значений начиная с (r, c). */
const column = (ev: ReturnType<typeof book>, r: number, c: number, n: number) =>
  Array.from({length: n}, (_, i) => text(ev.cell(0, r + i, c)))

const words = {'0:0': 'кот', '1:0': 'собака', '2:0': 'ёж', '0:1': '1.234', '1:1': '-2.5', '2:1': '7'}

describe('подъём скалярных функций на массив', () => {
  it('все функции из списков подъёма существуют', () => {
    for (const n of [...LIFT_ALL, ...Object.keys(LIFT_SOME)]) expect(FUNCTIONS[n], n).toBeDefined()
  })

  it('=LEN(A1:A3) разливается', () => {
    const ev = book({...words, '0:3': '=LEN(A1:A3)'})
    expect(column(ev, 0, 3, 4)).toEqual([3, 6, 2, null])
  })

  it('несколько аргументов и растягивание 1xN/Nx1', () => {
    const ev = book({...words, '0:3': '=ROUND(B1:B3;{0,1})'})
    expect([text(ev.cell(0, 0, 3)), text(ev.cell(0, 0, 4)), text(ev.cell(0, 2, 4))]).toEqual([1, 1.2, 7])
    expect(text(ev.cell(0, 1, 3))).toBe(-3)
  })

  it('диапазонные аргументы не поднимаются, скалярные — поднимаются', () => {
    const ev = book({...words, '0:3': '=COUNTIF(A1:A3;{"кот";"ёж";"рыба"})', '0:4': '=SUM(B1:B3)'})
    expect(column(ev, 0, 3, 3)).toEqual([1, 1, 0])
    expect(text(ev.cell(0, 0, 4))).toBeCloseTo(5.734)
    expect(ev.spillRangeOf(0, 0, 4)).toBeNull()
  })

  it('ошибка в элементе не роняет весь массив', () => {
    const ev = book({'0:0': '4', '1:0': 'x', '2:0': '-1', '0:2': '=SQRT(A1:A3)'})
    expect(column(ev, 0, 2, 3)).toEqual([2, '#VALUE!', '#NUM!'])
  })

  it('@ возвращает старое поведение (одно значение из своей строки)', () => {
    const ev = book({...words, '1:3': '=LEN(@A1:A3)'})
    expect(text(ev.cell(0, 1, 3))).toBe(6)
    expect(ev.spillRangeOf(0, 1, 3)).toBeNull()
  })

  it('IF, IFERROR и IFNA работают поэлементно', () => {
    const ev = book({
      '0:0': '1', '1:0': '5', '2:0': '0',
      '0:2': '=IF(A1:A3>2;"много";"мало")',
      '0:3': '=IFERROR(10/A1:A3;"—")',
      '0:4': '=IFNA(XLOOKUP({5;9};A1:A3;A1:A3);0)'
    })
    expect(column(ev, 0, 2, 3)).toEqual(['мало', 'много', 'мало'])
    expect(column(ev, 0, 3, 3)).toEqual([10, 2, '—'])
    expect(column(ev, 0, 4, 2)).toEqual([5, 0])
  })
})

describe('LET и LAMBDA', () => {
  it('LET: переменные, порядок, тень имени', () => {
    const ev = book({'0:0': '3', '0:1': '=LET(x;A1*2;y;x+1;x*y)'}, [{name: 'x', ref: '100'}])
    expect(ev.cell(0, 0, 1)).toBe(42)
    // вне LET имя x — именованная константа
    expect(calc(ev, 'x+LET(x;1;x)')).toBe(101)
  })

  it('LET с массивом и разливом', () => {
    const ev = book({'0:0': '=LET(s;SEQUENCE(3);s*s)'})
    expect(column(ev, 0, 0, 3)).toEqual([1, 4, 9])
  })

  it('переменные LET не видны в других ячейках', () => {
    const ev = book({'0:0': '=LET(q;5;B1)', '0:1': '=q'})
    expect(text(ev.cell(0, 0, 0))).toBe('#NAME?')
  })

  it('немедленный вызов лямбды и лямбда в ячейке без вызова', () => {
    const ev = book({'0:0': '=LAMBDA(a;b;a*b)(6;7)', '0:1': '=LAMBDA(x;x)'})
    expect(ev.cell(0, 0, 0)).toBe(42)
    expect(text(ev.cell(0, 0, 1))).toBe('#CALC!')
  })

  it('лямбда в переменной LET и замыкание', () => {
    const ev = book({'0:0': '=LET(k;10;f;LAMBDA(x;x*k);f(4)+f(1))'})
    expect(ev.cell(0, 0, 0)).toBe(50)
  })

  it('именованная лямбда и рекурсия', () => {
    const names = [
      {name: 'Гипотенуза', ref: 'LAMBDA(a;b;SQRT(a^2+b^2))'},
      {name: 'Факт', ref: 'LAMBDA(n;IF(n<=1;1;n*Факт(n-1)))'},
      {name: 'Вечно', ref: 'LAMBDA(n;Вечно(n+1))'}
    ]
    const ev = book({'0:0': '=Гипотенуза(3;4)', '0:1': '=Факт(10)', '0:2': '=Вечно(1)'}, names)
    expect(ev.cell(0, 0, 0)).toBe(5)
    expect(ev.cell(0, 0, 1)).toBe(3628800)
    expect(text(ev.cell(0, 0, 2))).toBe('#NUM!')
  })

  it('ISOMITTED и пропущенный аргумент', () => {
    const ev = book({}, [{name: 'Наценка', ref: 'LAMBDA(x;p;x*(1+IF(ISOMITTED(p);0.2;p)))'}])
    expect(calc(ev, 'Наценка(100)')).toBeCloseTo(120)
    expect(calc(ev, 'Наценка(100;0.5)')).toBeCloseTo(150)
    expect(calc(ev, 'Наценка(1;2;3)')).toBe('#VALUE!')
  })

  it('MAP, REDUCE, SCAN, BYROW, BYCOL, MAKEARRAY', () => {
    const ev = book({
      '0:0': '1', '0:1': '2', '1:0': '3', '1:1': '4',
      '0:3': '=MAP(A1:B2;LAMBDA(v;v*10))',
      '3:0': '=REDUCE(0;A1:B2;LAMBDA(acc;v;acc+v))',
      '4:0': '=SCAN(0;A1:B2;LAMBDA(acc;v;acc+v))',
      '6:0': '=BYROW(A1:B2;LAMBDA(r;SUM(r)))',
      '8:0': '=BYCOL(A1:B2;LAMBDA(c;MAX(c)))',
      '9:0': '=MAKEARRAY(2;3;LAMBDA(r;c;r*c))'
    })
    expect([ev.cell(0, 0, 3), ev.cell(0, 0, 4), ev.cell(0, 1, 3), ev.cell(0, 1, 4)]).toEqual([10, 20, 30, 40])
    expect(ev.cell(0, 3, 0)).toBe(10)
    expect([ev.cell(0, 4, 0), ev.cell(0, 4, 1), ev.cell(0, 5, 0), ev.cell(0, 5, 1)]).toEqual([1, 3, 6, 10])
    expect(column(ev, 6, 0, 2)).toEqual([3, 7])
    expect([ev.cell(0, 8, 0), ev.cell(0, 8, 1)]).toEqual([3, 4])
    expect([ev.cell(0, 9, 0), ev.cell(0, 9, 2), ev.cell(0, 10, 2)]).toEqual([1, 3, 6])
  })

  it('REDUCE может собирать массив (VSTACK)', () => {
    const ev = book({'0:2': '=REDUCE("x";{1,2};LAMBDA(a;v;VSTACK(a;v*2)))'})
    expect(column(ev, 0, 2, 3)).toEqual(['x', 2, 4])
  })

  it('ошибки параметров', () => {
    const ev = book({})
    expect(calc(ev, 'LET(1;2;3)')).toBe('#VALUE!')
    expect(calc(ev, 'LAMBDA(x;x;x)(1)')).toBe('#VALUE!')
    expect(calc(ev, 'MAP({1,2};5)')).toBe('#VALUE!')
  })
})
