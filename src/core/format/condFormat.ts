// Условное форматирование: правила вычисляются по показанным значениям листа.
// Статистика диапазона (min/max, среднее, топ-N, дубликаты) считается один раз
// на правило и кэшируется — объект живёт до следующего изменения книги.

import {scalarOf} from '@core/formula/evaluator'
import {translateFormula} from '@core/formula/refShift'
import {FormulaError, compareValues, rawToValue, toBoolean, toText} from '@core/formula/values'
import type {CellValue} from '@core/formula/values'
import type {SheetDisplay} from '@core/format/display'
import {defaultThresholds, ICON_SETS} from '@core/format/icons'
import type {IconSetName} from '@core/format/icons'
import type {CFRule, CFStyle, CompareOperator, ConditionalFormat, CellRange} from '@/redux/types'

export interface CFResult {
  style?: CFStyle
  /**
   * Гистограмма: полоса от from до to (доли ширины 0..1). axis — положение оси,
   * если в диапазоне есть отрицательные числа.
   */
  bar?: {from: number; to: number; color: string; negative?: boolean; axis?: number}
  /** Значок набора; hideValue — показывать только значок. */
  icon?: {set: IconSetName; index: number; hideValue?: boolean}
}

/** Цвет отрицательной гистограммы по умолчанию (как в Excel). */
export const NEGATIVE_BAR = '#FF0000'

interface CFSheet {
  condFormats?: ConditionalFormat[]
  dataState: Record<string, string>
  rowsCount: number
  colsCount: number
}

interface Stats {
  nums: number[]
  min: number
  max: number
  mean: number
  counts: Map<string, number>
  sorted: number[]
}

const BIG_AREA = 50000

function keyOf(v: CellValue): string | null {
  if (v === null || v === '') return null
  if (v instanceof FormulaError) return v.text
  return typeof v === 'string' ? 's:' + v.toLowerCase() : typeof v + ':' + String(v)
}

/** Сравнение значения с операндами правила (как cellIs / проверка данных). */
export function compareOp(op: CompareOperator, v: CellValue, a: CellValue, b?: CellValue): boolean {
  const cmp = (x: CellValue, y: CellValue) => {
    try {
      return compareValues(x, y)
    } catch {
      return NaN
    }
  }
  switch (op) {
    case 'between': {
      const lo = cmp(v, a)
      const hi = cmp(v, b ?? a)
      return lo >= 0 && hi <= 0
    }
    case 'notBetween': {
      const lo = cmp(v, a)
      const hi = cmp(v, b ?? a)
      return lo < 0 || hi > 0
    }
    case 'equal': return cmp(v, a) === 0
    case 'notEqual': return cmp(v, a) !== 0
    case 'greaterThan': return cmp(v, a) > 0
    case 'lessThan': return cmp(v, a) < 0
    case 'greaterThanOrEqual': return cmp(v, a) >= 0
    case 'lessThanOrEqual': return cmp(v, a) <= 0
  }
}

/** Значение операнда: формула (с относительным сдвигом от угла диапазона) или литерал. */
export function operandValue(
    text: string, display: SheetDisplay, sheetIndex: number,
    range: CellRange, r: number, c: number
): CellValue {
  const t = String(text ?? '').trim()
  if (t.startsWith('=')) {
    const body = translateFormula(t, r - range.r1, c - range.c1).slice(1)
    try {
      return scalarOf(display.ev.expression(body, sheetIndex, r, c))
    } catch (e) {
      return e instanceof FormulaError ? e : new FormulaError('ERROR')
    }
  }
  return rawToValue(t)
}

function hex(c: string): [number, number, number] {
  const m = /^#?([0-9a-f]{6})$/i.exec(c.trim())
  const n = m ? parseInt(m[1], 16) : 0
  return [(n >> 16) & 255, (n >> 8) & 255, n & 255]
}

/** Цвет между a и b (t = 0..1). */
export function mixColor(a: string, b: string, t: number): string {
  const x = hex(a)
  const y = hex(b)
  const k = Math.max(0, Math.min(1, t))
  const ch = (i: number) => Math.round(x[i] + (y[i] - x[i]) * k).toString(16).padStart(2, '0')
  return '#' + ch(0) + ch(1) + ch(2)
}

export class CondFormatter {
  private stats = new Map<string, Stats>()

  constructor(
    private readonly sheet: CFSheet,
    private readonly sheetIndex: number,
    private readonly display: SheetDisplay
  ) {}

  get active(): boolean {
    return !!this.sheet.condFormats?.length
  }

  private value(r: number, c: number): CellValue {
    return this.display.cell(this.sheetIndex, r, c).value
  }

  /** Диапазон правила, обрезанный по листу (A:A не перебираем до миллиона). */
  private clip(g: CellRange): CellRange {
    return {
      r1: g.r1, c1: g.c1,
      r2: Math.min(g.r2, this.sheet.rowsCount - 1),
      c2: Math.min(g.c2, this.sheet.colsCount - 1)
    }
  }

  private statsOf(cf: ConditionalFormat): Stats {
    let st = this.stats.get(cf.id)
    if (st) return st
    const g = this.clip(cf.range)
    const nums: number[] = []
    const counts = new Map<string, number>()
    const visit = (r: number, c: number) => {
      const v = this.value(r, c)
      if (typeof v === 'number') nums.push(v)
      const k = keyOf(v)
      if (k !== null) counts.set(k, (counts.get(k) || 0) + 1)
    }
    const area = (g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1)
    if (area > BIG_AREA) {
      for (const id of Object.keys(this.sheet.dataState)) {
        const i = id.indexOf(':')
        const r = +id.slice(0, i)
        const c = +id.slice(i + 1)
        if (r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) visit(r, c)
      }
    } else {
      for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) visit(r, c)
    }
    const sorted = [...nums].sort((a, b) => a - b)
    st = {
      nums,
      min: sorted.length ? sorted[0] : 0,
      max: sorted.length ? sorted[sorted.length - 1] : 0,
      mean: nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : 0,
      counts,
      sorted
    }
    this.stats.set(cf.id, st)
    return st
  }

  private percentile(st: Stats, p: number): number {
    const s = st.sorted
    if (!s.length) return 0
    const x = (s.length - 1) * p
    const lo = Math.floor(x)
    const hi = Math.ceil(x)
    return s[lo] + (s[hi] - s[lo]) * (x - lo)
  }

  /** Полоса гистограммы: от нуля, а при отрицательных числах — от оси. */
  private bar(st: Stats, v: number, color: string, negative?: string): NonNullable<CFResult['bar']> {
    const MIN_LEN = 0.02
    if (st.min >= 0) {
      const len = st.max > 0 ? v / st.max : 1
      return {from: 0, to: Math.max(MIN_LEN, Math.min(1, len)), color}
    }
    if (st.max <= 0) {
      // всё отрицательное: ось справа, полосы растут влево
      const len = st.min < 0 ? v / st.min : 1
      return {from: 1 - Math.max(MIN_LEN, Math.min(1, len)), to: 1, color: negative || NEGATIVE_BAR, negative: true, axis: 1}
    }
    const span = st.max - st.min
    const axis = -st.min / span
    if (v >= 0) return {from: axis, to: Math.min(1, axis + Math.max(MIN_LEN, v / span)), color, axis}
    return {from: Math.max(0, axis - Math.max(MIN_LEN, -v / span)), to: axis, color: negative || NEGATIVE_BAR, negative: true, axis}
  }

  /** Номер значка: последний порог, который значение достигает. */
  private iconIndex(st: Stats, v: number, rule: Extract<CFRule, {type: 'iconSet'}>): number {
    const count = ICON_SETS[rule.set].length
    const th = rule.thresholds && rule.thresholds.length === count - 1 ? rule.thresholds : defaultThresholds(count)
    const kind = rule.kind || 'percent'
    let index = 0
    th.forEach((t, i) => {
      const limit = kind === 'number' ? t
        : kind === 'percentile' ? this.percentile(st, t / 100)
        : st.min + (st.max - st.min) * t / 100
      if (v >= limit) index = i + 1
    })
    return rule.reverse ? count - 1 - index : index
  }

  /** Срабатывает ли правило-подсветка для ячейки. */
  private matches(cf: ConditionalFormat, rule: CFRule, r: number, c: number, v: CellValue): boolean {
    switch (rule.type) {
      case 'cellIs': {
        if (v === null || v === '' || v instanceof FormulaError) return false
        const a = operandValue(rule.formula1, this.display, this.sheetIndex, cf.range, r, c)
        const b = rule.formula2 !== undefined
          ? operandValue(rule.formula2, this.display, this.sheetIndex, cf.range, r, c)
          : undefined
        if (a instanceof FormulaError || b instanceof FormulaError) return false
        return compareOp(rule.operator, v, a, b)
      }
      case 'containsText': {
        if (v === null || v instanceof FormulaError) return rule.operator === 'notContains'
        const text = toText(v).toLowerCase()
        const needle = rule.text.toLowerCase()
        switch (rule.operator) {
          case 'beginsWith': return text.startsWith(needle)
          case 'endsWith': return text.endsWith(needle)
          case 'notContains': return !text.includes(needle)
          default: return text.includes(needle)
        }
      }
      case 'top10': {
        if (typeof v !== 'number') return false
        const st = this.statsOf(cf)
        const n = rule.percent
          ? Math.max(1, Math.floor(st.sorted.length * rule.rank / 100))
          : Math.max(1, Math.floor(rule.rank))
        if (!st.sorted.length) return false
        return rule.bottom
          ? v <= st.sorted[Math.min(n, st.sorted.length) - 1]
          : v >= st.sorted[Math.max(0, st.sorted.length - n)]
      }
      case 'aboveAverage': {
        if (typeof v !== 'number') return false
        const st = this.statsOf(cf)
        return rule.below ? v < st.mean : v > st.mean
      }
      case 'duplicateValues': {
        const k = keyOf(v)
        if (k === null) return false
        const n = this.statsOf(cf).counts.get(k) || 0
        return rule.unique ? n === 1 : n > 1
      }
      case 'blanks': {
        const blank = v === null || v === ''
        return rule.not ? !blank : blank
      }
      case 'expression': {
        const res = operandValue(rule.formula.startsWith('=') ? rule.formula : '=' + rule.formula,
            this.display, this.sheetIndex, cf.range, r, c)
        if (res instanceof FormulaError) return false
        try {
          return toBoolean(res)
        } catch {
          return false
        }
      }
      default:
        return false
    }
  }

  /** Оформление ячейки по всем правилам (первое подходящее главнее). */
  cell(r: number, c: number): CFResult | null {
    const list = this.sheet.condFormats
    if (!list || !list.length) return null
    let out: CFResult | null = null
    let v: CellValue | undefined
    for (const cf of list) {
      const g = cf.range
      if (r < g.r1 || r > g.r2 || c < g.c1 || c > g.c2) continue
      if (v === undefined) v = this.value(r, c)
      const rule = cf.rule
      if (rule.type === 'colorScale') {
        if (typeof v !== 'number' || out?.style?.backgroundColor) continue
        const st = this.statsOf(cf)
        const cols = rule.colors
        let color: string
        if (st.max === st.min) {
          color = cols[cols.length > 2 ? 1 : 0]
        } else if (cols.length > 2) {
          const mid = this.percentile(st, 0.5)
          color = v <= mid
            ? mixColor(cols[0], cols[1], mid === st.min ? 1 : (v - st.min) / (mid - st.min))
            : mixColor(cols[1], cols[2], st.max === mid ? 1 : (v - mid) / (st.max - mid))
        } else {
          color = mixColor(cols[0], cols[1], (v - st.min) / (st.max - st.min))
        }
        const prev: CFResult = out || {}
        out = {...prev, style: {...prev.style, backgroundColor: color}}
        continue
      }
      if (rule.type === 'dataBar') {
        if (typeof v !== 'number' || out?.bar) continue
        const prev: CFResult = out || {}
        out = {...prev, bar: this.bar(this.statsOf(cf), v, rule.color, rule.negativeColor)}
        continue
      }
      if (rule.type === 'iconSet') {
        if (typeof v !== 'number' || out?.icon) continue
        const prev: CFResult = out || {}
        out = {...prev, icon: {set: rule.set, index: this.iconIndex(this.statsOf(cf), v, rule), hideValue: rule.showValue === false}}
        continue
      }
      if (!this.matches(cf, rule, r, c, v)) continue
      const style = {...rule.style}
      const prev: CFResult = out || {}
      // свойства, уже заданные правилом выше по приоритету, не перебиваем
      if (prev.style) {
        for (const k of Object.keys(prev.style) as Array<keyof CFStyle>) {
          if (prev.style[k] !== undefined) style[k] = prev.style[k]
        }
      }
      out = {...prev, style}
    }
    return out
  }
}
