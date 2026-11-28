// Проверка данных: поиск правила для ячейки, элементы списка и проверка ввода.

import {Matrix} from '@core/formula/matrix'
import {createEvaluator, scalarOf} from '@core/formula/evaluator'
import type {NameLike} from '@core/formula/evaluator'
import {translateFormula} from '@core/formula/refShift'
import {FormulaError, formatValue, rawToValue, toBoolean} from '@core/formula/values'
import type {CellValue} from '@core/formula/values'
import type {SheetDisplay} from '@core/format/display'
import {compareOp, operandValue} from '@core/format/condFormat'
import type {DataValidation, SheetState} from '@/redux/types'

/** Правило проверки, действующее на ячейку (последнее добавленное главнее). */
export function findValidation(sheet: Pick<SheetState, 'validations'>, r: number, c: number): DataValidation | undefined {
  const list = sheet.validations
  if (!list) return undefined
  for (let i = list.length - 1; i >= 0; i--) {
    const g = list[i].range
    if (r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) return list[i]
  }
  return undefined
}

/** Элементы выпадающего списка: "Да,Нет" или значения диапазона "=$A$1:$A$5". */
export function listItems(v: DataValidation, display: SheetDisplay, sheetIndex: number, r = v.range.r1, c = v.range.c1): string[] {
  const f = String(v.formula1 ?? '').trim()
  if (f.startsWith('=')) {
    const body = translateFormula(f, r - v.range.r1, c - v.range.c1).slice(1)
    try {
      const res = display.ev.expression(body, sheetIndex, r, c)
      const vals = res instanceof Matrix ? res.values() : [res]
      return vals
          .filter(x => x !== null && x !== '' && !(x instanceof FormulaError))
          .map(x => formatValue(x as CellValue))
    } catch {
      return []
    }
  }
  const text = f.replace(/^"|"$/g, '')
  const sep = text.includes(',') ? ',' : text.includes(';') ? ';' : ','
  return text.split(sep).map(s => s.trim()).filter(Boolean)
}

const sameText = (a: string, b: string) => a.trim().toLowerCase() === b.trim().toLowerCase()

/**
 * Допустимо ли значение raw для ячейки (r, c) по правилу v.
 * sheets/names нужны только для типа custom (формула с подставленным значением).
 */
export function checkValue(
    v: DataValidation, raw: string, display: SheetDisplay, sheetIndex: number,
    r: number, c: number, names?: NameLike[]
): boolean {
  const text = raw ?? ''
  if (text === '') return v.allowBlank !== false
  const value = rawToValue(text)
  if (v.type === 'list') {
    const items = listItems(v, display, sheetIndex, r, c)
    return items.some(it => sameText(it, text) ||
      (typeof value === 'number' && rawToValue(it) === value))
  }
  if (v.type === 'custom') {
    const sheets = display.sheets.map((s, i) => i === sheetIndex
      ? {...s, dataState: {...s.dataState, [`${r}:${c}`]: text}}
      : s)
    const ev = createEvaluator(sheets, names)
    const f = String(v.formula1).startsWith('=') ? v.formula1 : '=' + v.formula1
    const body = translateFormula(f, r - v.range.r1, c - v.range.c1).slice(1)
    try {
      return toBoolean(scalarOf(ev.expression(body, sheetIndex, r, c)))
    } catch {
      return false
    }
  }
  let subject: CellValue
  if (v.type === 'textLength') {
    subject = text.length
  } else {
    if (typeof value !== 'number') return false
    if (v.type === 'whole' && !Number.isInteger(value)) return false
    if (v.type === 'time' && (value < 0 || value >= 1)) return false
    subject = value
  }
  const a = operandValue(v.formula1, display, sheetIndex, v.range, r, c)
  const b = v.formula2 !== undefined && v.formula2 !== ''
    ? operandValue(v.formula2, display, sheetIndex, v.range, r, c)
    : undefined
  if (a instanceof FormulaError || b instanceof FormulaError) return false
  return compareOp(v.operator || 'between', subject, a, b)
}
