// Отображение ячейки: значение (формула или ввод) + формат числа + автоформат
// результата формулы (TODAY() -> дата, SUM по ₽-ячейкам -> ₽) + выравнивание Excel.

import {Evaluator, createEvaluator} from '@core/formula/evaluator'
import type {NameLike, SheetLike} from '@core/formula/evaluator'
import {parseFormula} from '@core/formula/parser'
import type {Node} from '@core/formula/parser'
import {FUNCTIONS} from '@core/formula/functions'
import {FormulaError, dateTextKind, formatGeneral, rawToValue} from '@core/formula/values'
import type {CellValue} from '@core/formula/values'
import {formatNumber, formatText, isGeneral, isTextFormat, localizeGeneral, presetFormat} from '@core/format/numfmt'

export interface DisplaySheet extends SheetLike {
  stylesState: Record<string, {numFmt?: string} | undefined>
}

export interface CellDisplay {
  text: string
  /** Цвет из формата ([Red]) — перекрывает цвет шрифта. */
  color?: string
  /** Выравнивание по умолчанию для типа значения (если пользователь не задал). */
  align: 'left' | 'right' | 'center'
  value: CellValue
}

let boolLabels: [string, string] = ['TRUE', 'FALSE']

/** Подписи логических значений для текущего языка (ИСТИНА/ЛОЖЬ и т.п.). */
export function setBooleanLabels(t: string, f: string): void {
  boolLabels = [t, f]
}

const CANONICAL_NUM = /^-?\d+(\.\d+)?(e[-+]?\d+)?$/i

function kindFormat(kind: 'date' | 'datetime' | 'time'): string {
  return presetFormat(kind)
}

export class SheetDisplay {
  readonly ev: Evaluator

  constructor(readonly sheets: DisplaySheet[], ev?: Evaluator, readonly names?: NameLike[]) {
    this.ev = ev ?? createEvaluator(sheets, names)
  }

  private fmtOf(sheet: number, row: number, col: number): string | undefined {
    return this.sheets[sheet]?.stylesState[`${row}:${col}`]?.numFmt
  }

  /** Формат, который Excel назначил бы результату формулы автоматически. */
  inferFormat(node: Node, sheet: number, depth = 0): string | undefined {
    if (depth > 6) return undefined
    switch (node.k) {
      case 'call': {
        const fn = FUNCTIONS[node.name]
        if (!fn?.returns) return undefined
        if (fn.returns !== 'pass') return kindFormat(fn.returns)
        for (const i of fn.passArgs || [0]) {
          const arg = node.args[i]
          const f = arg && this.inferFormat(arg, sheet, depth + 1)
          if (f) return f
        }
        return undefined
      }
      case 'ref':
      case 'range': {
        const s = node.sheet === undefined ? sheet : this.ev.src.sheetIndex(node.sheet)
        if (s < 0) return undefined
        const row = node.k === 'ref' ? node.row : node.r1
        const col = node.k === 'ref' ? node.col : node.c1
        const explicit = this.fmtOf(s, row, col)
        if (explicit && !isGeneral(explicit) && !isTextFormat(explicit)) return explicit
        const raw = this.sheets[s]?.dataState[`${row}:${col}`]
        if (!raw) return undefined
        if (raw.startsWith('=')) {
          try {
            return this.inferFormat(parseFormula(raw.slice(1)), s, depth + 1)
          } catch {
            return undefined
          }
        }
        const kind = dateTextKind(raw)
        return kind ? kindFormat(kind) : undefined
      }
      case 'bin': {
        if (!['+', '-', '*', '/'].includes(node.op)) return undefined
        const a = this.inferFormat(node.a, sheet, depth + 1)
        const b = this.inferFormat(node.b, sheet, depth + 1)
        const dateA = a && /[dy]/i.test(a)
        const dateB = b && /[dy]/i.test(b)
        if (node.op === '-' && dateA && dateB) return undefined // разница дат — дни
        if (node.op === '*' || node.op === '/') {
          const f = a || b
          return f && !/[dyhs]/i.test(f) ? f : undefined
        }
        return a || b
      }
      case 'un':
        return this.inferFormat(node.a, sheet, depth + 1)
      default:
        return undefined
    }
  }

  /** Всё, что нужно для показа ячейки. */
  /** Действующий числовой формат ячейки (свой или выведенный из формулы). */
  formatAt(sheet: number, row: number, col: number): string | undefined {
    return this.fmtOf(sheet, row, col)
  }

  cell(sheet: number, row: number, col: number): CellDisplay {
    const raw = this.sheets[sheet]?.dataState[`${row}:${col}`]
    const fmt = this.fmtOf(sheet, row, col)
    if (raw == null || raw === '') {
      // пустая ячейка может быть частью разлитого массива
      const v = this.ev.cell(sheet, row, col)
      return v === null ? {text: '', align: 'left', value: null} : this.formatResult(v, fmt)
    }
    if (!raw.startsWith('=')) {
      if (isTextFormat(fmt)) {
        return {text: raw, align: 'left', value: raw}
      }
      const v = rawToValue(raw)
      if (typeof v === 'number') {
        if (!isGeneral(fmt)) {
          const f = formatNumber(v, fmt)
          return {...f, align: 'right', value: v}
        }
        const text = CANONICAL_NUM.test(raw.trim()) ? localizeGeneral(raw.trim()) : raw
        return {text, align: 'right', value: v}
      }
      if (typeof v === 'boolean') {
        return {text: v ? boolLabels[0] : boolLabels[1], align: 'center', value: v}
      }
      if (v instanceof FormulaError) {
        return {text: v.text, align: 'center', value: v}
      }
      const text = v ?? ''
      const f = formatText(text, fmt)
      return {...f, align: 'left', value: text}
    }
    const v = this.ev.cell(sheet, row, col)
    return this.formatResult(v, fmt)
  }

  /** Формат для только что введённой формулы (или undefined). */
  formatForFormula(raw: string, sheet: number): string | undefined {
    if (!raw.startsWith('=')) return undefined
    try {
      return this.inferFormat(parseFormula(raw.slice(1)), sheet)
    } catch {
      return undefined
    }
  }

  private formatResult(v: CellValue, fmt: string | undefined): CellDisplay {
    if (v instanceof FormulaError) {
      return {text: v.text, align: 'center', value: v}
    }
    if (v === null) {
      return {text: '', align: 'left', value: v}
    }
    if (typeof v === 'boolean') {
      return {text: v ? boolLabels[0] : boolLabels[1], align: 'center', value: v}
    }
    if (typeof v === 'string') {
      return {...formatText(v, fmt), align: 'left', value: v}
    }
    // автоформат (TODAY() -> дата) назначается при вводе формулы, как в Excel,
    // а при показе используется только сохранённый формат ячейки
    const f = isGeneral(fmt) ? undefined : fmt
    if (f && !isTextFormat(f)) {
      return {...formatNumber(v, f), align: 'right', value: v}
    }
    return {text: localizeGeneral(formatGeneral(v)), align: 'right', value: v}
  }
}
