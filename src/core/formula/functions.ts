// Реестр функций формул. Единый источник для движка и панели функций.
// Аргумент — Val: скаляр, ошибка или Matrix (диапазон/массив).
// Описания на разных языках — в functionDocs.ts.

import {Matrix} from '@core/formula/matrix'
import type {Val} from '@core/formula/matrix'
import type {Node} from '@core/formula/parser'
import type {CallContext} from '@core/formula/evaluator'
import {
  FormulaError,
  LambdaValue,
  compareValues,
  dateToSerial,
  nowSerial,
  parseDateText,
  serialToParts,
  todaySerial,
  toBoolean,
  toNumber,
  toText
} from '@core/formula/values'
import type {CellValue, Scalar} from '@core/formula/values'
import {formatNumber} from '@core/format/numfmt'

export type FunctionCategory =
  | 'math' | 'stat' | 'logic' | 'text' | 'date' | 'lookup' | 'info' | 'finance'

export const CATEGORIES: FunctionCategory[] =
  ['math', 'stat', 'logic', 'text', 'date', 'lookup', 'info', 'finance']

/** Формат результата: date/time — автоформат ячейки, pass — как у аргументов. */
export type ReturnHint = 'date' | 'datetime' | 'time' | 'pass'

export interface FormulaFunction {
  name: string
  category: FunctionCategory
  syntax: string
  returns?: ReturnHint
  /** Аргументы, по которым наследуется формат при returns: 'pass'. */
  passArgs?: number[]
  apply?: (args: Val[], ctx: CallContext) => Val
  lazy?: (nodes: Node[], ctx: CallContext) => Val
  /**
   * Может вернуть массив (динамический разлив): always — всегда,
   * args — если массив пришёл в аргументах.
   */
  array?: 'always' | 'args'
  /**
   * Скалярные аргументы, по которым функция «поднимается» на массив (=LEN(A1:A3)
   * разливается): all — все, список индексов или предикат по индексу.
   */
  lift?: 'all' | number[] | ((i: number) => boolean)
}

// ---------------- хелперы аргументов ----------------

function scalar(v: Val | undefined): Scalar {
  if (v === undefined) return null
  const x = v instanceof Matrix ? v.get(0, 0) : v
  if (x instanceof FormulaError) throw x
  return x
}

function num(a: Val[], i: number, def?: number): number {
  if ((a[i] === undefined || a[i] === '') && def !== undefined) return def
  return toNumber(scalar(a[i]))
}

function int(a: Val[], i: number, def?: number): number {
  return Math.trunc(num(a, i, def))
}

function str(a: Val[], i: number, def = ''): string {
  if (a[i] === undefined) return def
  return toText(scalar(a[i]))
}

function bool(a: Val[], i: number, def: boolean): boolean {
  if (a[i] === undefined || a[i] === '') return def
  return toBoolean(scalar(a[i]))
}

function matrix(v: Val | undefined): Matrix {
  if (v instanceof Matrix) return v
  if (v instanceof FormulaError) throw v
  return Matrix.of([[v === undefined ? null : v]])
}

/**
 * Числа из аргументов по правилам SUM: в ссылках и массивах текст/логика/пустые
 * пропускаются, в литералах — приводятся. Ошибки пробрасываются.
 */
function nums(args: Val[], countLogical = false): number[] {
  const out: number[] = []
  for (const a of args) {
    if (a instanceof FormulaError) throw a
    if (a instanceof Matrix) {
      for (const v of a.values()) {
        if (v instanceof FormulaError) throw v
        if (typeof v === 'number') out.push(v)
        else if (countLogical && typeof v === 'boolean') out.push(v ? 1 : 0)
      }
    } else if (a !== null && a !== '') {
      out.push(toNumber(a))
    }
  }
  return out
}

/** Все значения аргументов плоско (ошибки остаются значениями). */
function flat(args: Val[]): CellValue[] {
  const out: CellValue[] = []
  for (const a of args) {
    if (a instanceof Matrix) out.push(...a.values())
    else out.push(a)
  }
  return out
}

function sum(xs: number[]): number {
  let s = 0
  for (const x of xs) s += x
  return s
}

function mean(xs: number[]): number {
  if (!xs.length) throw new FormulaError('DIV/0', 'No numbers')
  return sum(xs) / xs.length
}

function variance(xs: number[], population: boolean): number {
  const n = xs.length
  if (n < (population ? 1 : 2)) throw new FormulaError('DIV/0', 'Not enough data')
  const m = sum(xs) / n
  let ss = 0
  for (const x of xs) ss += (x - m) * (x - m)
  return ss / (population ? n : n - 1)
}

function roundTo(x: number, digits: number): number {
  const f = Math.pow(10, digits)
  const v = Math.abs(x) * f
  // поправка на представление: 2.675 -> 2.68 как в Excel
  const r = Math.round(v + 1e-9 * Math.max(1, v)) / f
  return x < 0 ? -r : r
}

function factorial(n: number): number {
  const k = Math.floor(n)
  if (k < 0) throw new FormulaError('NUM', 'FACT of negative')
  let res = 1
  for (let i = 2; i <= k; i++) res *= i
  return res
}

function gcd2(a: number, b: number): number {
  a = Math.abs(Math.floor(a))
  b = Math.abs(Math.floor(b))
  while (b) [a, b] = [b, a % b]
  return a
}

function percentile(xs: number[], k: number, exclusive = false): number {
  const s = xs.slice().sort((x, y) => x - y)
  const n = s.length
  if (!n || k < 0 || k > 1) throw new FormulaError('NUM')
  let pos: number
  if (exclusive) {
    pos = k * (n + 1) - 1
    if (pos < 0 || pos > n - 1) throw new FormulaError('NUM')
  } else {
    pos = k * (n - 1)
  }
  const lo = Math.floor(pos)
  const hi = Math.ceil(pos)
  return s[lo] + (s[hi] - s[lo]) * (pos - lo)
}

// ---------------- критерии COUNTIF/SUMIF ----------------

type Criterion = (v: CellValue) => boolean

function wildcardRegex(pattern: string): RegExp {
  let re = ''
  for (let i = 0; i < pattern.length; i++) {
    const ch = pattern[i]
    if (ch === '~' && i + 1 < pattern.length) {
      re += pattern[++i].replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
    } else if (ch === '*') {
      re += '.*'
    } else if (ch === '?') {
      re += '.'
    } else {
      re += ch.replace(/[.*+?^${}()|[\]\\]/g, '\\$&')
    }
  }
  return new RegExp(`^${re}$`, 'i')
}

export function makeCriterion(c: Scalar): Criterion {
  if (typeof c === 'number' || typeof c === 'boolean') {
    return v => v === c || (typeof v === 'string' && v.trim() !== '' && Number(v) === c)
  }
  const text = c === null ? '' : c
  const m = /^(<=|>=|<>|=|<|>)?(.*)$/s.exec(text)!
  const op = m[1] || '='
  const operand = m[2]
  const n = operand.trim() !== '' && !Number.isNaN(Number(operand)) ? Number(operand)
    : parseDateText(operand)
  if (n !== null) {
    return v => {
      if (v instanceof FormulaError) return false
      let x: number | null = typeof v === 'number' ? v : null
      if (typeof v === 'string' && v.trim() !== '' && !Number.isNaN(Number(v))) x = Number(v)
      if (x === null) return op === '<>'
      switch (op) {
        case '=': return x === n
        case '<>': return x !== n
        case '<': return x < n
        case '>': return x > n
        case '<=': return x <= n
        default: return x >= n
      }
    }
  }
  if (op === '=' || op === '<>') {
    if (operand === '') {
      // "=" — пустые, "<>" — непустые
      return op === '='
        ? v => v === null || v === ''
        : v => !(v === null || v === '')
    }
    const re = wildcardRegex(operand)
    return op === '='
      ? v => !(v instanceof FormulaError) && re.test(v === null ? '' : toText(v))
      : v => v instanceof FormulaError || !re.test(v === null ? '' : toText(v))
  }
  // текстовые < > сравниваются лексикографически
  return v => {
    if (typeof v !== 'string') return false
    const cmp = compareValues(v, operand)
    switch (op) {
      case '<': return cmp < 0
      case '>': return cmp > 0
      case '<=': return cmp <= 0
      default: return cmp >= 0
    }
  }
}

/** Индексы ячеек, проходящих все пары (диапазон, критерий). */
function matchIfs(pairs: Array<[Val, Val]>): {rows: number; cols: number; ok: boolean[]} {
  const first = matrix(pairs[0][0])
  const ok = new Array(first.rows * first.cols).fill(true)
  for (const [rangeV, critV] of pairs) {
    const range = matrix(rangeV)
    if (range.rows !== first.rows || range.cols !== first.cols) {
      throw new FormulaError('VALUE', 'Ranges differ in size')
    }
    const crit = makeCriterion(scalar(critV))
    const vals = range.values()
    for (let i = 0; i < vals.length; i++) {
      if (ok[i] && !crit(vals[i])) ok[i] = false
    }
  }
  return {rows: first.rows, cols: first.cols, ok}
}

function pickNums(range: Val, ok: boolean[]): number[] {
  const vals = matrix(range).values()
  const out: number[] = []
  for (let i = 0; i < ok.length; i++) {
    if (!ok[i]) continue
    const v = vals[i]
    if (v instanceof FormulaError) throw v
    if (typeof v === 'number') out.push(v)
  }
  return out
}

function ifsPairs(a: Val[], start: number): Array<[Val, Val]> {
  const pairs: Array<[Val, Val]> = []
  for (let i = start; i + 1 < a.length; i += 2) pairs.push([a[i], a[i + 1]])
  if (!pairs.length) throw new FormulaError('VALUE', 'No criteria')
  return pairs
}

// ---------------- поиск ----------------

function eqLookup(a: CellValue, b: Scalar): boolean {
  if (a instanceof FormulaError) return false
  if (typeof b === 'string' && /[*?~]/.test(b) && typeof a === 'string') {
    return wildcardRegex(b).test(a)
  }
  if (a === null) return b === '' || b === null
  try {
    return compareValues(a, b) === 0 && typeof a === typeof b
  } catch {
    return false
  }
}

/** Позиция в векторе: exact (0), меньше-или-равно (1, отсортировано), больше-или-равно (-1). */
function lookupIndex(vec: CellValue[], value: Scalar, mode: number): number {
  if (mode === 0) {
    return vec.findIndex(v => eqLookup(v, value))
  }
  let best = -1
  for (let i = 0; i < vec.length; i++) {
    const v = vec[i]
    if (v === null || v instanceof FormulaError) continue
    if ((typeof v === 'string') !== (typeof value === 'string')) continue
    const c = compareValues(v, value)
    if (mode > 0) {
      if (c <= 0) best = i
      else break // отсортированный вектор: дальше только больше
    } else if (c >= 0) {
      best = i
    } else {
      break
    }
  }
  return best
}

/** XLOOKUP: точное совпадение с запасными режимами 0/-1/1/2. */
function xlookupIndex(vec: CellValue[], value: Scalar, matchMode: number, reverse: boolean): number {
  const order = vec.map((_, i) => i)
  if (reverse) order.reverse()
  const re = matchMode === 2 && typeof value === 'string' ? wildcardRegex(value) : null
  let near = -1
  let nearV: CellValue = null
  for (const i of order) {
    const v = vec[i]
    if (v instanceof FormulaError || v === null) continue
    if (re) {
      if (typeof v === 'string' && re.test(v)) return i
      continue
    }
    const c = (() => {
      try {
        return compareValues(v, value)
      } catch {
        return NaN
      }
    })()
    if (c === 0 && typeof v === typeof value) return i
    if (matchMode === -1 && c < 0 && (near < 0 || compareValues(v, nearV) > 0)) {
      near = i
      nearV = v
    }
    if (matchMode === 1 && c > 0 && (near < 0 || compareValues(v, nearV) < 0)) {
      near = i
      nearV = v
    }
  }
  return near
}

// ---------------- даты ----------------

function serial(a: Val[], i: number): number {
  const v = scalar(a[i])
  if (typeof v === 'string') {
    const d = parseDateText(v)
    if (d === null) throw new FormulaError('VALUE', 'Not a date')
    return d
  }
  const n = toNumber(v)
  if (n < 0) throw new FormulaError('NUM')
  return n
}

function addMonths(s: number, months: number, endOfMonth: boolean): number {
  const p = serialToParts(s)
  const total = p.y * 12 + (p.m - 1) + months
  const y = Math.floor(total / 12)
  const m = total % 12 + 1
  const last = new Date(Date.UTC(y, m, 0)).getUTCDate()
  return dateToSerial(y, m, endOfMonth ? last : Math.min(p.d, last))
}

function isWeekend(s: number): boolean {
  const dow = serialToParts(s).dow
  return dow === 0 || dow === 6
}

function holidaySet(v: Val | undefined): Set<number> {
  if (v === undefined) return new Set()
  return new Set(nums([v]).map(Math.floor))
}

// ---------------- финансы ----------------

function pmt(rate: number, nper: number, pv: number, fv = 0, type = 0): number {
  if (rate === 0) return -(pv + fv) / nper
  const f = Math.pow(1 + rate, nper)
  return -(rate * (fv + pv * f)) / ((1 + rate * type) * (f - 1))
}

// ---------------- реестр ----------------

const reg = (fns: FormulaFunction[]): Record<string, FormulaFunction> => {
  const map: Record<string, FormulaFunction> = {}
  for (const f of fns) map[f.name] = f
  return map
}

function transpose(rows: CellValue[][]): CellValue[][] {
  return rows[0] ? rows[0].map((_, c) => rows.map(r => r[c] ?? null)) : []
}

/** Строка нужной ширины: недостающее — #N/A (как в VSTACK/HSTACK). */
function padLine(line: CellValue[], width: number): CellValue[] {
  const out = line.slice(0, width)
  while (out.length < width) out.push(new FormulaError('NA'))
  return out
}

/** TOCOL/TOROW: [ignore] 1 — пустые, 2 — ошибки, 3 — оба; [scan_by_column]. */
function flatten(a: Val[]): CellValue[] {
  let rows = matrix(a[0]).toArray()
  const ignore = a[1] === undefined || a[1] === '' ? 0 : int(a, 1)
  if (a[2] !== undefined && a[2] !== '' && bool(a, 2, false)) rows = transpose(rows)
  return rows.flat().filter(v =>
    !((ignore & 1) && (v === null || v === '')) && !((ignore & 2) && v instanceof FormulaError))
}

const ignoreErr = <T>(f: () => T, fallback: T): T => {
  try {
    return f()
  } catch (e) {
    if (e instanceof FormulaError) return fallback
    throw e
  }
}

/** Вычисляет ленивый аргумент и ловит ошибку как значение. */
function tryArg(ctx: CallContext, node: Node | undefined): Val {
  if (!node) return null
  try {
    const v = ctx.arg(node)
    if (v instanceof Matrix && v.rows === 1 && v.cols === 1) {
      return v.get(0, 0)
    }
    return v
  } catch (e) {
    if (e instanceof FormulaError) return e
    throw e
  }
}

/** Вычисляет ленивый аргумент, ошибку возвращает значением (матрица не разворачивается). */
function tryVal(ctx: CallContext, node: Node | undefined, def: Val = null): Val {
  if (!node) return def
  try {
    return ctx.arg(node)
  } catch (e) {
    if (e instanceof FormulaError) return e
    throw e
  }
}

const isArr = (v: Val): v is Matrix => v instanceof Matrix && v.rows * v.cols > 1

/** Поэлементно по нескольким значениям с растягиванием 1xN/Nx1 (как в операторах). */
function zipCells(vals: Val[], f: (xs: CellValue[]) => CellValue): Matrix {
  let rows = 1
  let cols = 1
  for (const v of vals) {
    if (v instanceof Matrix) {
      rows = Math.max(rows, v.rows)
      cols = Math.max(cols, v.cols)
    }
  }
  const pick = (v: Val, r: number, c: number): CellValue => {
    if (!(v instanceof Matrix)) return v
    const rr = v.rows === 1 ? 0 : r
    const cc = v.cols === 1 ? 0 : c
    return rr < v.rows && cc < v.cols ? v.get(rr, cc) : new FormulaError('NA')
  }
  const out: CellValue[][] = []
  for (let r = 0; r < rows; r++) {
    const line: CellValue[] = []
    for (let c = 0; c < cols; c++) {
      try {
        line.push(f(vals.map(v => pick(v, r, c))))
      } catch (e) {
        if (!(e instanceof FormulaError)) throw e
        line.push(e)
      }
    }
    out.push(line)
  }
  return Matrix.of(out)
}

/** Аргумент-лямбда. */
function lam(v: Val | undefined): LambdaValue {
  if (v instanceof LambdaValue) return v
  if (v instanceof FormulaError) throw v
  throw new FormulaError('VALUE', 'Expected LAMBDA')
}

/** Вызов лямбды; ctx — контекст ячейки. */
function call(ctx: CallContext, f: LambdaValue, ...args: Val[]): Val {
  return ctx.ev.invoke(f, args, ctx.sheet, ctx.row, ctx.col)
}

/** Скаляр из результата лямбды для MAP/SCAN/BYROW: массив внутри ячейки — #CALC!. */
function one(v: Val): CellValue {
  if (!(v instanceof Matrix)) return v
  if (v.rows === 1 && v.cols === 1) return v.get(0, 0)
  return new FormulaError('CALC', 'Nested arrays are not supported')
}

function isErr(v: Val): boolean {
  const x = v instanceof Matrix && v.rows * v.cols === 1 ? v.get(0, 0) : v
  return x instanceof FormulaError
}

function subtotal(code: number, args: Val[]): number {
  const xs = nums(args)
  switch (code % 100) {
    case 1: return mean(xs)
    case 2: return xs.length
    case 3: return flat(args).filter(v => v !== null && v !== '').length
    case 4: return xs.length ? Math.max(...xs) : 0
    case 5: return xs.length ? Math.min(...xs) : 0
    case 6: return xs.reduce((p, x) => p * x, 1)
    case 7: return Math.sqrt(variance(xs, false))
    case 8: return Math.sqrt(variance(xs, true))
    case 9: return sum(xs)
    case 10: return variance(xs, false)
    case 11: return variance(xs, true)
    default: throw new FormulaError('VALUE', 'Bad SUBTOTAL code')
  }
}

export const FUNCTIONS: Record<string, FormulaFunction> = reg([
  // ===== Математические =====
  {name: 'SUM', category: 'math', syntax: 'SUM(number1, [number2], …)', returns: 'pass', passArgs: [0], apply: a => sum(nums(a))},
  {name: 'PRODUCT', category: 'math', syntax: 'PRODUCT(number1, …)', apply: a => nums(a).reduce((x, y) => x * y, 1)},
  {name: 'ABS', category: 'math', syntax: 'ABS(number)', apply: a => Math.abs(num(a, 0))},
  {name: 'SIGN', category: 'math', syntax: 'SIGN(number)', apply: a => Math.sign(num(a, 0))},
  {name: 'SQRT', category: 'math', syntax: 'SQRT(number)', apply: a => {
    const x = num(a, 0)
    if (x < 0) throw new FormulaError('NUM')
    return Math.sqrt(x)
  }},
  {name: 'POWER', category: 'math', syntax: 'POWER(number, power)', apply: a => Math.pow(num(a, 0), num(a, 1))},
  {name: 'EXP', category: 'math', syntax: 'EXP(number)', apply: a => Math.exp(num(a, 0))},
  {name: 'LN', category: 'math', syntax: 'LN(number)', apply: a => {
    const x = num(a, 0)
    if (x <= 0) throw new FormulaError('NUM')
    return Math.log(x)
  }},
  {name: 'LOG', category: 'math', syntax: 'LOG(number, [base])', apply: a => {
    const x = num(a, 0)
    if (x <= 0) throw new FormulaError('NUM')
    return Math.log(x) / Math.log(num(a, 1, 10))
  }},
  {name: 'LOG10', category: 'math', syntax: 'LOG10(number)', apply: a => Math.log10(num(a, 0))},
  {name: 'MOD', category: 'math', syntax: 'MOD(number, divisor)', apply: a => {
    const n = num(a, 0)
    const d = num(a, 1)
    if (d === 0) throw new FormulaError('DIV/0')
    return n - d * Math.floor(n / d) // знак делителя, как в Excel
  }},
  {name: 'QUOTIENT', category: 'math', syntax: 'QUOTIENT(numerator, denominator)', apply: a => {
    const d = num(a, 1)
    if (d === 0) throw new FormulaError('DIV/0')
    return Math.trunc(num(a, 0) / d)
  }},
  {name: 'INT', category: 'math', syntax: 'INT(number)', apply: a => Math.floor(num(a, 0))},
  {name: 'TRUNC', category: 'math', syntax: 'TRUNC(number, [digits])', apply: a => {
    const f = Math.pow(10, int(a, 1, 0))
    return Math.trunc(num(a, 0) * f) / f
  }},
  {name: 'ROUND', category: 'math', syntax: 'ROUND(number, digits)', returns: 'pass', passArgs: [0], apply: a => roundTo(num(a, 0), int(a, 1, 0))},
  {name: 'ROUNDUP', category: 'math', syntax: 'ROUNDUP(number, digits)', apply: a => {
    const f = Math.pow(10, int(a, 1, 0))
    const x = num(a, 0)
    const v = Math.ceil(Math.abs(x) * f - 1e-9) / f
    return x < 0 ? -v : v
  }},
  {name: 'ROUNDDOWN', category: 'math', syntax: 'ROUNDDOWN(number, digits)', apply: a => {
    const f = Math.pow(10, int(a, 1, 0))
    return Math.trunc(num(a, 0) * f + (num(a, 0) >= 0 ? 1e-9 : -1e-9)) / f
  }},
  {name: 'MROUND', category: 'math', syntax: 'MROUND(number, multiple)', apply: a => {
    const m = num(a, 1)
    return m === 0 ? 0 : Math.round(num(a, 0) / m) * m
  }},
  {name: 'CEILING', category: 'math', syntax: 'CEILING(number, [significance])', apply: a => {
    const s = num(a, 1, 1)
    return s === 0 ? 0 : Math.ceil(num(a, 0) / s) * s
  }},
  {name: 'CEILING.MATH', category: 'math', syntax: 'CEILING.MATH(number, [significance])', apply: a => {
    const s = Math.abs(num(a, 1, 1))
    return s === 0 ? 0 : Math.ceil(num(a, 0) / s) * s
  }},
  {name: 'FLOOR', category: 'math', syntax: 'FLOOR(number, [significance])', apply: a => {
    const s = num(a, 1, 1)
    return s === 0 ? 0 : Math.floor(num(a, 0) / s) * s
  }},
  {name: 'FLOOR.MATH', category: 'math', syntax: 'FLOOR.MATH(number, [significance])', apply: a => {
    const s = Math.abs(num(a, 1, 1))
    return s === 0 ? 0 : Math.floor(num(a, 0) / s) * s
  }},
  {name: 'EVEN', category: 'math', syntax: 'EVEN(number)', apply: a => {
    const x = num(a, 0)
    const v = Math.ceil(Math.abs(x) / 2) * 2
    return x < 0 ? -v : v
  }},
  {name: 'ODD', category: 'math', syntax: 'ODD(number)', apply: a => {
    const x = num(a, 0)
    let v = Math.ceil(Math.abs(x))
    if (v % 2 === 0) v++
    return x < 0 ? -v : v
  }},
  {name: 'PI', category: 'math', syntax: 'PI()', apply: () => Math.PI},
  {name: 'RAND', category: 'math', syntax: 'RAND()', apply: () => Math.random()},
  {name: 'RANDBETWEEN', category: 'math', syntax: 'RANDBETWEEN(bottom, top)', apply: a => {
    const lo = Math.ceil(num(a, 0))
    const hi = Math.floor(num(a, 1))
    if (hi < lo) throw new FormulaError('NUM')
    return lo + Math.floor(Math.random() * (hi - lo + 1))
  }},
  {name: 'DEGREES', category: 'math', syntax: 'DEGREES(angle)', apply: a => num(a, 0) * 180 / Math.PI},
  {name: 'RADIANS', category: 'math', syntax: 'RADIANS(angle)', apply: a => num(a, 0) * Math.PI / 180},
  {name: 'SIN', category: 'math', syntax: 'SIN(number)', apply: a => Math.sin(num(a, 0))},
  {name: 'COS', category: 'math', syntax: 'COS(number)', apply: a => Math.cos(num(a, 0))},
  {name: 'TAN', category: 'math', syntax: 'TAN(number)', apply: a => Math.tan(num(a, 0))},
  {name: 'ASIN', category: 'math', syntax: 'ASIN(number)', apply: a => Math.asin(num(a, 0))},
  {name: 'ACOS', category: 'math', syntax: 'ACOS(number)', apply: a => Math.acos(num(a, 0))},
  {name: 'ATAN', category: 'math', syntax: 'ATAN(number)', apply: a => Math.atan(num(a, 0))},
  {name: 'ATAN2', category: 'math', syntax: 'ATAN2(x, y)', apply: a => Math.atan2(num(a, 1), num(a, 0))},
  {name: 'FACT', category: 'math', syntax: 'FACT(number)', apply: a => factorial(num(a, 0))},
  {name: 'COMBIN', category: 'math', syntax: 'COMBIN(number, chosen)', apply: a => {
    const n = int(a, 0)
    const k = int(a, 1)
    if (k > n || k < 0) throw new FormulaError('NUM')
    return Math.round(factorial(n) / (factorial(k) * factorial(n - k)))
  }},
  {name: 'GCD', category: 'math', syntax: 'GCD(number1, …)', apply: a => nums(a).reduce((x, y) => gcd2(x, y), 0)},
  {name: 'LCM', category: 'math', syntax: 'LCM(number1, …)', apply: a => nums(a).reduce((x, y) => (x === 0 || y === 0 ? 0 : Math.abs(x * y) / gcd2(x, y)), 1)},
  {name: 'SUMSQ', category: 'math', syntax: 'SUMSQ(number1, …)', apply: a => sum(nums(a).map(x => x * x))},
  {name: 'SUMPRODUCT', category: 'math', syntax: 'SUMPRODUCT(array1, [array2], …)', apply: a => {
    const ms = a.map(matrix)
    const n = ms[0].rows * ms[0].cols
    if (ms.some(m => m.rows * m.cols !== n)) throw new FormulaError('VALUE', 'Size mismatch')
    const vals = ms.map(m => m.values())
    let s = 0
    for (let i = 0; i < n; i++) {
      let p = 1
      for (const v of vals) {
        const x = v[i]
        if (x instanceof FormulaError) throw x
        p *= typeof x === 'number' ? x : typeof x === 'boolean' ? (x ? 1 : 0) : 0
      }
      s += p
    }
    return s
  }},
  {name: 'SUMIF', category: 'math', syntax: 'SUMIF(range, criteria, [sum_range])', apply: a => {
    const {ok} = matchIfs([[a[0], a[1]]])
    return sum(pickNums(a[2] !== undefined ? a[2] : a[0], ok))
  }},
  {name: 'SUMIFS', category: 'math', syntax: 'SUMIFS(sum_range, range1, criteria1, …)', apply: a => {
    const {ok} = matchIfs(ifsPairs(a, 1))
    return sum(pickNums(a[0], ok))
  }},
  {name: 'SUBTOTAL', category: 'math', syntax: 'SUBTOTAL(function_num, ref1, …)', apply: a => subtotal(int(a, 0), a.slice(1))},

  // ===== Статистические =====
  {name: 'AVERAGE', category: 'stat', syntax: 'AVERAGE(number1, …)', returns: 'pass', passArgs: [0], apply: a => mean(nums(a))},
  {name: 'AVG', category: 'stat', syntax: 'AVG(number1, …)', apply: a => mean(nums(a))},
  {name: 'AVERAGEA', category: 'stat', syntax: 'AVERAGEA(value1, …)', apply: a => {
    const vals = flat(a).filter(v => v !== null)
    return mean(vals.map(v => (typeof v === 'number' ? v : v === true ? 1 : 0)))
  }},
  {name: 'AVERAGEIF', category: 'stat', syntax: 'AVERAGEIF(range, criteria, [average_range])', apply: a => {
    const {ok} = matchIfs([[a[0], a[1]]])
    return mean(pickNums(a[2] !== undefined ? a[2] : a[0], ok))
  }},
  {name: 'AVERAGEIFS', category: 'stat', syntax: 'AVERAGEIFS(average_range, range1, criteria1, …)', apply: a => {
    const {ok} = matchIfs(ifsPairs(a, 1))
    return mean(pickNums(a[0], ok))
  }},
  {name: 'MIN', category: 'stat', syntax: 'MIN(number1, …)', returns: 'pass', passArgs: [0], apply: a => {
    const xs = nums(a)
    return xs.length ? Math.min(...xs) : 0
  }},
  {name: 'MAX', category: 'stat', syntax: 'MAX(number1, …)', returns: 'pass', passArgs: [0], apply: a => {
    const xs = nums(a)
    return xs.length ? Math.max(...xs) : 0
  }},
  {name: 'MINIFS', category: 'stat', syntax: 'MINIFS(min_range, range1, criteria1, …)', apply: a => {
    const xs = pickNums(a[0], matchIfs(ifsPairs(a, 1)).ok)
    return xs.length ? Math.min(...xs) : 0
  }},
  {name: 'MAXIFS', category: 'stat', syntax: 'MAXIFS(max_range, range1, criteria1, …)', apply: a => {
    const xs = pickNums(a[0], matchIfs(ifsPairs(a, 1)).ok)
    return xs.length ? Math.max(...xs) : 0
  }},
  {name: 'COUNT', category: 'stat', syntax: 'COUNT(value1, …)', apply: a => {
    let n = 0
    for (const v of a) {
      if (v instanceof Matrix) {
        for (const x of v.values()) if (typeof x === 'number') n++
      } else if (typeof v === 'number' || (typeof v === 'string' && v !== '' && !Number.isNaN(Number(v)))) {
        n++
      } else if (typeof v === 'boolean') {
        n++
      }
    }
    return n
  }},
  {name: 'COUNTA', category: 'stat', syntax: 'COUNTA(value1, …)', apply: a => flat(a).filter(v => v !== null && v !== '').length},
  {name: 'COUNTBLANK', category: 'stat', syntax: 'COUNTBLANK(range)', apply: a => flat(a).filter(v => v === null || v === '').length},
  {name: 'COUNTIF', category: 'stat', syntax: 'COUNTIF(range, criteria)', apply: a => matchIfs([[a[0], a[1]]]).ok.filter(Boolean).length},
  {name: 'COUNTIFS', category: 'stat', syntax: 'COUNTIFS(range1, criteria1, …)', apply: a => matchIfs(ifsPairs(a, 0)).ok.filter(Boolean).length},
  {name: 'MEDIAN', category: 'stat', syntax: 'MEDIAN(number1, …)', apply: a => {
    const xs = nums(a).sort((x, y) => x - y)
    if (!xs.length) throw new FormulaError('NUM')
    const mid = Math.floor(xs.length / 2)
    return xs.length % 2 ? xs[mid] : (xs[mid - 1] + xs[mid]) / 2
  }},
  {name: 'MODE', category: 'stat', syntax: 'MODE(number1, …)', apply: a => {
    const xs = nums(a)
    const counts = new Map<number, number>()
    let best = NaN
    let bestC = 1
    for (const x of xs) {
      const c = (counts.get(x) || 0) + 1
      counts.set(x, c)
      if (c > bestC) {
        bestC = c
        best = x
      }
    }
    if (Number.isNaN(best)) throw new FormulaError('NA')
    return best
  }},
  {name: 'STDEV', category: 'stat', syntax: 'STDEV(number1, …)', apply: a => Math.sqrt(variance(nums(a), false))},
  {name: 'STDEVP', category: 'stat', syntax: 'STDEVP(number1, …)', apply: a => Math.sqrt(variance(nums(a), true))},
  {name: 'VAR', category: 'stat', syntax: 'VAR(number1, …)', apply: a => variance(nums(a), false)},
  {name: 'VARP', category: 'stat', syntax: 'VARP(number1, …)', apply: a => variance(nums(a), true)},
  {name: 'CORREL', category: 'stat', syntax: 'CORREL(array1, array2)', apply: a => {
    const xs = matrix(a[0]).values()
    const ys = matrix(a[1]).values()
    const px: number[] = []
    const py: number[] = []
    for (let i = 0; i < Math.min(xs.length, ys.length); i++) {
      if (typeof xs[i] === 'number' && typeof ys[i] === 'number') {
        px.push(xs[i] as number)
        py.push(ys[i] as number)
      }
    }
    const n = px.length
    if (n < 2) throw new FormulaError('DIV/0')
    const mx = sum(px) / n
    const my = sum(py) / n
    let sxy = 0
    let sx = 0
    let sy = 0
    for (let i = 0; i < n; i++) {
      sxy += (px[i] - mx) * (py[i] - my)
      sx += (px[i] - mx) ** 2
      sy += (py[i] - my) ** 2
    }
    if (sx === 0 || sy === 0) throw new FormulaError('DIV/0')
    return sxy / Math.sqrt(sx * sy)
  }},
  {name: 'GEOMEAN', category: 'stat', syntax: 'GEOMEAN(number1, …)', apply: a => {
    const xs = nums(a)
    if (!xs.length || xs.some(x => x <= 0)) throw new FormulaError('NUM')
    return Math.exp(sum(xs.map(Math.log)) / xs.length)
  }},
  {name: 'RANK', category: 'stat', syntax: 'RANK(number, ref, [order])', apply: a => {
    const x = num(a, 0)
    const xs = nums([a[1]])
    if (!xs.includes(x)) throw new FormulaError('NA')
    const asc = num(a, 2, 0) !== 0
    return 1 + xs.filter(v => (asc ? v < x : v > x)).length
  }},
  {name: 'LARGE', category: 'stat', syntax: 'LARGE(array, k)', apply: a => {
    const xs = nums([a[0]]).sort((x, y) => y - x)
    const k = int(a, 1)
    if (k < 1 || k > xs.length) throw new FormulaError('NUM')
    return xs[k - 1]
  }},
  {name: 'SMALL', category: 'stat', syntax: 'SMALL(array, k)', apply: a => {
    const xs = nums([a[0]]).sort((x, y) => x - y)
    const k = int(a, 1)
    if (k < 1 || k > xs.length) throw new FormulaError('NUM')
    return xs[k - 1]
  }},
  {name: 'PERCENTILE', category: 'stat', syntax: 'PERCENTILE(array, k)', apply: a => percentile(nums([a[0]]), num(a, 1))},
  {name: 'QUARTILE', category: 'stat', syntax: 'QUARTILE(array, quart)', apply: a => {
    const q = int(a, 1)
    if (q < 0 || q > 4) throw new FormulaError('NUM')
    return percentile(nums([a[0]]), q / 4)
  }},

  // ===== Логические =====
  {name: 'IF', category: 'logic', syntax: 'IF(condition, value_if_true, [value_if_false])', returns: 'pass', passArgs: [1, 2], lazy: (n, ctx) => {
    const c = ctx.arg(n[0])
    if (isArr(c)) {
      // =IF(A1:A5>2, "да", "нет") — по элементу условия
      const yes = n[1] ? tryVal(ctx, n[1]) : true
      const no = n[2] ? tryVal(ctx, n[2]) : false
      return zipCells([c, yes, no], ([x, y, z]) => {
        if (x instanceof FormulaError) return x
        return toBoolean(x) ? y : z
      })
    }
    const cond = toBoolean(scalar(c))
    if (cond) return n[1] ? ctx.arg(n[1]) : true
    return n[2] ? ctx.arg(n[2]) : false
  }},
  {name: 'IFS', category: 'logic', syntax: 'IFS(condition1, value1, [condition2, value2], …)', lazy: (n, ctx) => {
    for (let i = 0; i + 1 < n.length; i += 2) {
      if (toBoolean(scalar(ctx.arg(n[i])))) return ctx.arg(n[i + 1])
    }
    throw new FormulaError('NA')
  }},
  {name: 'IFERROR', category: 'logic', syntax: 'IFERROR(value, value_if_error)', returns: 'pass', passArgs: [0], lazy: (n, ctx) => {
    const v = tryArg(ctx, n[0])
    if (isArr(v)) {
      const fb = tryVal(ctx, n[1], '')
      return zipCells([v, fb], ([x, y]) => (x instanceof FormulaError ? y : x))
    }
    return isErr(v) ? ctx.arg(n[1]) : v
  }},
  {name: 'IFNA', category: 'logic', syntax: 'IFNA(value, value_if_na)', returns: 'pass', passArgs: [0], lazy: (n, ctx) => {
    const v = tryArg(ctx, n[0])
    if (isArr(v)) {
      const fb = tryVal(ctx, n[1], '')
      return zipCells([v, fb], ([x, y]) => (x instanceof FormulaError && x.code === 'NA' ? y : x))
    }
    const x = v instanceof Matrix ? v.get(0, 0) : v
    return x instanceof FormulaError && x.code === 'NA' ? ctx.arg(n[1]) : v
  }},
  {name: 'SWITCH', category: 'logic', syntax: 'SWITCH(expression, value1, result1, …, [default])', lazy: (n, ctx) => {
    const v = scalar(ctx.arg(n[0]))
    let i = 1
    for (; i + 1 < n.length; i += 2) {
      if (compareValues(v, scalar(ctx.arg(n[i]))) === 0) return ctx.arg(n[i + 1])
    }
    if (i < n.length) return ctx.arg(n[i])
    throw new FormulaError('NA')
  }},
  {name: 'CHOOSE', category: 'logic', syntax: 'CHOOSE(index, value1, value2, …)', lazy: (n, ctx) => {
    const i = Math.trunc(toNumber(scalar(ctx.arg(n[0]))))
    if (i < 1 || i >= n.length) throw new FormulaError('VALUE')
    return ctx.arg(n[i])
  }},
  {name: 'AND', category: 'logic', syntax: 'AND(logical1, …)', apply: a => flat(a).filter(v => v !== null && v !== '').every(v => toBoolean(v))},
  {name: 'OR', category: 'logic', syntax: 'OR(logical1, …)', apply: a => flat(a).filter(v => v !== null && v !== '').some(v => toBoolean(v))},
  {name: 'NOT', category: 'logic', syntax: 'NOT(logical)', apply: a => !toBoolean(scalar(a[0]))},
  {name: 'XOR', category: 'logic', syntax: 'XOR(logical1, …)', apply: a => flat(a).filter(v => v !== null && v !== '' && toBoolean(v)).length % 2 === 1},
  {name: 'TRUE', category: 'logic', syntax: 'TRUE()', apply: () => true},
  {name: 'FALSE', category: 'logic', syntax: 'FALSE()', apply: () => false},

  {name: 'LET', category: 'logic', syntax: 'LET(name1, value1, [name2, value2], …, calculation)', returns: 'pass', lazy: (n, ctx) => {
    if (n.length < 3 || n.length % 2 === 0) throw new FormulaError('VALUE', 'LET needs name/value pairs')
    return ctx.ev.withScope(bind => {
      for (let i = 0; i + 1 < n.length; i += 2) {
        const nm = n[i]
        if (nm.k !== 'name') throw new FormulaError('VALUE', 'Bad LET name')
        bind(nm.name, tryVal(ctx, n[i + 1]))
      }
      return ctx.arg(n[n.length - 1])
    })
  }},
  {name: 'LAMBDA', category: 'logic', syntax: 'LAMBDA([parameter1, …], calculation)', lazy: (n, ctx) => {
    if (!n.length) throw new FormulaError('VALUE', 'LAMBDA needs a calculation')
    const params = n.slice(0, -1).map(p => {
      if (p.k !== 'name') throw new FormulaError('VALUE', 'Bad LAMBDA parameter')
      return p.name
    })
    if (new Set(params.map(p => p.toUpperCase())).size !== params.length) {
      throw new FormulaError('VALUE', 'Duplicate LAMBDA parameter')
    }
    return ctx.ev.lambda(params, n[n.length - 1])
  }},
  {name: 'ISOMITTED', category: 'logic', syntax: 'ISOMITTED(argument)', lazy: (n, ctx) =>
    n[0]?.k === 'name' ? ctx.ev.isOmitted(n[0].name) : false},
  {name: 'MAP', category: 'logic', syntax: 'MAP(array1, [array2], …, lambda)', apply: (a, ctx) => {
    if (a.length < 2) throw new FormulaError('VALUE')
    const f = lam(a[a.length - 1])
    const arrays = a.slice(0, -1)
    for (const x of arrays) if (x instanceof FormulaError) throw x
    return zipCells(arrays, xs => one(call(ctx, f, ...xs)))
  }},
  {name: 'REDUCE', category: 'logic', syntax: 'REDUCE([initial_value], array, lambda)', apply: (a, ctx) => {
    const f = lam(a[a.length - 1])
    const arr = matrix(a.length >= 3 ? a[1] : a[0])
    let acc: Val = a.length >= 3 && a[0] !== '' ? a[0] : 0
    for (const v of arr.values()) acc = call(ctx, f, acc, v)
    return acc
  }},
  {name: 'SCAN', category: 'logic', syntax: 'SCAN([initial_value], array, lambda)', apply: (a, ctx) => {
    const f = lam(a[a.length - 1])
    const arr = matrix(a.length >= 3 ? a[1] : a[0])
    let acc: Val = a.length >= 3 && a[0] !== '' ? a[0] : 0
    return Matrix.of(arr.toArray().map(line => line.map(v => {
      acc = call(ctx, f, acc, v)
      return one(acc)
    })))
  }},
  {name: 'BYROW', category: 'logic', syntax: 'BYROW(array, lambda)', apply: (a, ctx) => {
    const arr = matrix(a[0])
    const f = lam(a[1])
    const out: CellValue[][] = []
    for (let r = 0; r < arr.rows; r++) out.push([one(call(ctx, f, arr.row(r)))])
    return Matrix.of(out)
  }},
  {name: 'BYCOL', category: 'logic', syntax: 'BYCOL(array, lambda)', apply: (a, ctx) => {
    const arr = matrix(a[0])
    const f = lam(a[1])
    const line: CellValue[] = []
    for (let c = 0; c < arr.cols; c++) line.push(one(call(ctx, f, arr.col(c))))
    return Matrix.of([line])
  }},
  {name: 'MAKEARRAY', category: 'logic', syntax: 'MAKEARRAY(rows, columns, lambda)', apply: (a, ctx) => {
    const rows = int(a, 0)
    const cols = int(a, 1)
    if (rows < 1 || cols < 1) throw new FormulaError('VALUE')
    if (rows * cols > 1000000) throw new FormulaError('NUM')
    const f = lam(a[2])
    const out: CellValue[][] = []
    for (let r = 1; r <= rows; r++) {
      const line: CellValue[] = []
      for (let c = 1; c <= cols; c++) line.push(one(call(ctx, f, r, c)))
      out.push(line)
    }
    return Matrix.of(out)
  }},

  // ===== Текстовые =====
  {name: 'CONCAT', category: 'text', syntax: 'CONCAT(text1, …)', apply: a => flat(a).map(toText).join('')},
  {name: 'CONCATENATE', category: 'text', syntax: 'CONCATENATE(text1, …)', apply: a => a.map(v => toText(scalar(v))).join('')},
  {name: 'TEXTJOIN', category: 'text', syntax: 'TEXTJOIN(delimiter, ignore_empty, text1, …)', apply: a => {
    const sep = str(a, 0)
    // совместимость со старым вариантом TEXTJOIN(разделитель; диапазон)
    const hasFlag = a.length > 2 && !(a[1] instanceof Matrix)
    const skip = hasFlag ? bool(a, 1, true) : true
    return flat(a.slice(hasFlag ? 2 : 1)).map(toText).filter(s => !skip || s !== '').join(sep)
  }},
  {name: 'LEN', category: 'text', syntax: 'LEN(text)', apply: a => str(a, 0).length},
  {name: 'UPPER', category: 'text', syntax: 'UPPER(text)', apply: a => str(a, 0).toUpperCase()},
  {name: 'LOWER', category: 'text', syntax: 'LOWER(text)', apply: a => str(a, 0).toLowerCase()},
  {name: 'PROPER', category: 'text', syntax: 'PROPER(text)', apply: a => str(a, 0).toLowerCase().replace(/(^|[^\p{L}])(\p{L})/gu, (_, p, c) => p + c.toUpperCase())},
  {name: 'TRIM', category: 'text', syntax: 'TRIM(text)', apply: a => str(a, 0).trim().replace(/ +/g, ' ')},
  {name: 'CLEAN', category: 'text', syntax: 'CLEAN(text)', apply: a => str(a, 0).replace(/[\x00-\x1f]/g, '')},
  {name: 'LEFT', category: 'text', syntax: 'LEFT(text, [num_chars])', apply: a => str(a, 0).slice(0, Math.max(0, int(a, 1, 1)))},
  {name: 'RIGHT', category: 'text', syntax: 'RIGHT(text, [num_chars])', apply: a => {
    const n = int(a, 1, 1)
    return n <= 0 ? '' : str(a, 0).slice(-n)
  }},
  {name: 'MID', category: 'text', syntax: 'MID(text, start, num_chars)', apply: a => {
    const s = int(a, 1)
    if (s < 1) throw new FormulaError('VALUE')
    return str(a, 0).substr(s - 1, Math.max(0, int(a, 2)))
  }},
  {name: 'REPT', category: 'text', syntax: 'REPT(text, times)', apply: a => str(a, 0).repeat(Math.max(0, int(a, 1)))},
  {name: 'EXACT', category: 'text', syntax: 'EXACT(text1, text2)', apply: a => str(a, 0) === str(a, 1)},
  {name: 'FIND', category: 'text', syntax: 'FIND(find_text, within_text, [start])', apply: a => {
    const pos = str(a, 1).indexOf(str(a, 0), int(a, 2, 1) - 1)
    if (pos < 0) throw new FormulaError('VALUE', 'not found')
    return pos + 1
  }},
  {name: 'SEARCH', category: 'text', syntax: 'SEARCH(find_text, within_text, [start])', apply: a => {
    const text = str(a, 1)
    const start = int(a, 2, 1) - 1
    const re = new RegExp(wildcardRegex(str(a, 0)).source.slice(1, -1), 'i')
    const m = re.exec(text.slice(start))
    if (!m) throw new FormulaError('VALUE', 'not found')
    return start + m.index + 1
  }},
  {name: 'SUBSTITUTE', category: 'text', syntax: 'SUBSTITUTE(text, old_text, new_text, [instance])', apply: a => {
    const text = str(a, 0)
    const from = str(a, 1)
    const to = str(a, 2)
    if (!from) return text
    if (a[3] === undefined) return text.split(from).join(to)
    const n = int(a, 3)
    let idx = -1
    for (let i = 0; i < n; i++) {
      idx = text.indexOf(from, idx + 1)
      if (idx < 0) return text
    }
    return text.slice(0, idx) + to + text.slice(idx + from.length)
  }},
  {name: 'REPLACE', category: 'text', syntax: 'REPLACE(old_text, start, num_chars, new_text)', apply: a => {
    const t = str(a, 0)
    const s = int(a, 1) - 1
    return t.slice(0, s) + str(a, 3) + t.slice(s + int(a, 2))
  }},
  {name: 'TEXTBEFORE', category: 'text', syntax: 'TEXTBEFORE(text, delimiter)', apply: a => {
    const t = str(a, 0)
    const i = t.indexOf(str(a, 1))
    if (i < 0) throw new FormulaError('NA')
    return t.slice(0, i)
  }},
  {name: 'TEXTAFTER', category: 'text', syntax: 'TEXTAFTER(text, delimiter)', apply: a => {
    const t = str(a, 0)
    const d = str(a, 1)
    const i = t.indexOf(d)
    if (i < 0) throw new FormulaError('NA')
    return t.slice(i + d.length)
  }},
  {name: 'TEXT', category: 'text', syntax: 'TEXT(value, format_text)', apply: a => {
    const v = scalar(a[0])
    const n = typeof v === 'number' ? v : ignoreErr(() => toNumber(v), NaN)
    if (Number.isNaN(n)) return toText(v)
    return formatNumber(n, str(a, 1)).text
  }},
  {name: 'VALUE', category: 'text', syntax: 'VALUE(text)', apply: a => toNumber(scalar(a[0]))},
  {name: 'NUMBERVALUE', category: 'text', syntax: 'NUMBERVALUE(text, [decimal_separator], [group_separator])', apply: a => {
    let t = str(a, 0)
    const dec = str(a, 1, '.')
    const grp = str(a, 2, ',')
    t = t.split(grp).join('').split(dec).join('.').replace(/\s/g, '')
    return toNumber(t)
  }},
  {name: 'FIXED', category: 'text', syntax: 'FIXED(number, [decimals], [no_commas])', apply: a => {
    const d = int(a, 1, 2)
    const fmt = (bool(a, 2, false) ? '0' : '#,##0') + (d > 0 ? '.' + '0'.repeat(d) : '')
    return formatNumber(roundTo(num(a, 0), d), fmt).text
  }},
  {name: 'CHAR', category: 'text', syntax: 'CHAR(number)', apply: a => String.fromCharCode(int(a, 0))},
  {name: 'UNICHAR', category: 'text', syntax: 'UNICHAR(number)', apply: a => String.fromCodePoint(int(a, 0))},
  {name: 'CODE', category: 'text', syntax: 'CODE(text)', apply: a => {
    const s = str(a, 0)
    if (!s) throw new FormulaError('VALUE')
    return s.charCodeAt(0)
  }},
  {name: 'T', category: 'text', syntax: 'T(value)', apply: a => {
    const v = scalar(a[0])
    return typeof v === 'string' ? v : ''
  }},

  // ===== Дата и время =====
  {name: 'TODAY', category: 'date', syntax: 'TODAY()', returns: 'date', apply: () => todaySerial()},
  {name: 'NOW', category: 'date', syntax: 'NOW()', returns: 'datetime', apply: () => nowSerial()},
  {name: 'DATE', category: 'date', syntax: 'DATE(year, month, day)', returns: 'date', apply: a => {
    let y = int(a, 0)
    if (y < 1900) y += 1900
    // переполнение месяцев/дней разрешено, как в Excel: DATE(2024;14;1)
    const d = new Date(Date.UTC(y, int(a, 1) - 1, int(a, 2)))
    return dateToSerial(d.getUTCFullYear(), d.getUTCMonth() + 1, d.getUTCDate())
  }},
  {name: 'TIME', category: 'date', syntax: 'TIME(hour, minute, second)', returns: 'time', apply: a => {
    const t = (int(a, 0) * 3600 + int(a, 1) * 60 + int(a, 2)) / 86400
    return t - Math.floor(t)
  }},
  {name: 'DATEVALUE', category: 'date', syntax: 'DATEVALUE(date_text)', apply: a => {
    const d = parseDateText(str(a, 0))
    if (d === null) throw new FormulaError('VALUE')
    return Math.floor(d)
  }},
  {name: 'TIMEVALUE', category: 'date', syntax: 'TIMEVALUE(time_text)', apply: a => {
    const d = parseDateText(str(a, 0))
    if (d === null) throw new FormulaError('VALUE')
    return d - Math.floor(d)
  }},
  {name: 'YEAR', category: 'date', syntax: 'YEAR(date)', apply: a => serialToParts(serial(a, 0)).y},
  {name: 'MONTH', category: 'date', syntax: 'MONTH(date)', apply: a => serialToParts(serial(a, 0)).m},
  {name: 'DAY', category: 'date', syntax: 'DAY(date)', apply: a => serialToParts(serial(a, 0)).d},
  {name: 'HOUR', category: 'date', syntax: 'HOUR(time)', apply: a => serialToParts(serial(a, 0)).h},
  {name: 'MINUTE', category: 'date', syntax: 'MINUTE(time)', apply: a => serialToParts(serial(a, 0)).mi},
  {name: 'SECOND', category: 'date', syntax: 'SECOND(time)', apply: a => serialToParts(serial(a, 0)).s},
  {name: 'WEEKDAY', category: 'date', syntax: 'WEEKDAY(date, [return_type])', apply: a => {
    const dow = serialToParts(serial(a, 0)).dow // 0 = воскресенье
    const type = int(a, 1, 1)
    if (type === 2) return dow === 0 ? 7 : dow
    if (type === 3) return dow === 0 ? 6 : dow - 1
    return dow + 1
  }},
  {name: 'WEEKNUM', category: 'date', syntax: 'WEEKNUM(date, [return_type])', apply: a => {
    const s = Math.floor(serial(a, 0))
    const p = serialToParts(s)
    const jan1 = dateToSerial(p.y, 1, 1)
    const startDow = int(a, 1, 1) === 2 ? 1 : 0
    const offset = (serialToParts(jan1).dow - startDow + 7) % 7
    return Math.floor((s - jan1 + offset) / 7) + 1
  }},
  {name: 'ISOWEEKNUM', category: 'date', syntax: 'ISOWEEKNUM(date)', apply: a => {
    const s = Math.floor(serial(a, 0))
    const dow = (serialToParts(s).dow + 6) % 7 // пн = 0
    const thursday = s - dow + 3
    const y = serialToParts(thursday).y
    return Math.floor((thursday - dateToSerial(y, 1, 1)) / 7) + 1
  }},
  {name: 'EDATE', category: 'date', syntax: 'EDATE(start_date, months)', returns: 'date', apply: a => addMonths(serial(a, 0), int(a, 1), false)},
  {name: 'EOMONTH', category: 'date', syntax: 'EOMONTH(start_date, months)', returns: 'date', apply: a => addMonths(serial(a, 0), int(a, 1), true)},
  {name: 'DAYS', category: 'date', syntax: 'DAYS(end_date, start_date)', apply: a => Math.floor(serial(a, 0)) - Math.floor(serial(a, 1))},
  {name: 'DATEDIF', category: 'date', syntax: 'DATEDIF(start_date, end_date, unit)', apply: a => {
    const s = serial(a, 0)
    const e = serial(a, 1)
    if (e < s) throw new FormulaError('NUM')
    const ps = serialToParts(s)
    const pe = serialToParts(e)
    const unit = str(a, 2).toUpperCase()
    let months = (pe.y - ps.y) * 12 + (pe.m - ps.m)
    if (pe.d < ps.d) months--
    switch (unit) {
      case 'D': return Math.floor(e) - Math.floor(s)
      case 'M': return months
      case 'Y': return Math.floor(months / 12)
      case 'YM': return months % 12
      case 'MD': {
        const ref = pe.d >= ps.d ? 0 : new Date(Date.UTC(pe.y, pe.m - 1, 0)).getUTCDate()
        return pe.d - ps.d + ref
      }
      case 'YD': {
        let start = dateToSerial(pe.y, ps.m, ps.d)
        if (start > e) start = dateToSerial(pe.y - 1, ps.m, ps.d)
        return Math.floor(e) - Math.floor(start)
      }
      default: throw new FormulaError('NUM')
    }
  }},
  {name: 'YEARFRAC', category: 'date', syntax: 'YEARFRAC(start_date, end_date)', apply: a => {
    const s = serialToParts(serial(a, 0))
    const e = serialToParts(serial(a, 1))
    // базис 0 (US 30/360)
    let d1 = s.d
    let d2 = e.d
    if (d1 === 31) d1 = 30
    if (d2 === 31 && d1 >= 30) d2 = 30
    return Math.abs(((e.y - s.y) * 360 + (e.m - s.m) * 30 + (d2 - d1)) / 360)
  }},
  {name: 'NETWORKDAYS', category: 'date', syntax: 'NETWORKDAYS(start_date, end_date, [holidays])', apply: a => {
    let s = Math.floor(serial(a, 0))
    let e = Math.floor(serial(a, 1))
    const sign = e < s ? -1 : 1
    if (e < s) [s, e] = [e, s]
    const hol = holidaySet(a[2])
    let n = 0
    for (let d = s; d <= e; d++) {
      if (!isWeekend(d) && !hol.has(d)) n++
    }
    return n * sign
  }},
  {name: 'WORKDAY', category: 'date', syntax: 'WORKDAY(start_date, days, [holidays])', returns: 'date', apply: a => {
    let d = Math.floor(serial(a, 0))
    let left = int(a, 1)
    const step = left < 0 ? -1 : 1
    const hol = holidaySet(a[2])
    while (left !== 0) {
      d += step
      if (!isWeekend(d) && !hol.has(d)) left -= step
    }
    return d
  }},

  // ===== Ссылки и поиск =====
  {name: 'VLOOKUP', category: 'lookup', syntax: 'VLOOKUP(lookup_value, table_array, col_index, [range_lookup])', lazy: (n, ctx) => {
    const value = scalar(ctx.arg(n[0]))
    const table = matrix(ctx.arg(n[1]))
    const col = Math.trunc(toNumber(scalar(ctx.arg(n[2]))))
    const approx = n[3] ? toBoolean(scalar(ctx.arg(n[3]))) : true
    if (col < 1 || col > table.cols) throw new FormulaError('REF')
    const idx = lookupIndex(table.col(0).values(), value, approx ? 1 : 0)
    if (idx < 0) throw new FormulaError('NA')
    return table.get(idx, col - 1)
  }},
  {name: 'HLOOKUP', category: 'lookup', syntax: 'HLOOKUP(lookup_value, table_array, row_index, [range_lookup])', lazy: (n, ctx) => {
    const value = scalar(ctx.arg(n[0]))
    const table = matrix(ctx.arg(n[1]))
    const row = Math.trunc(toNumber(scalar(ctx.arg(n[2]))))
    const approx = n[3] ? toBoolean(scalar(ctx.arg(n[3]))) : true
    if (row < 1 || row > table.rows) throw new FormulaError('REF')
    const idx = lookupIndex(table.row(0).values(), value, approx ? 1 : 0)
    if (idx < 0) throw new FormulaError('NA')
    return table.get(row - 1, idx)
  }},
  {name: 'XLOOKUP', category: 'lookup', syntax: 'XLOOKUP(lookup_value, lookup_array, return_array, [if_not_found], [match_mode], [search_mode])', lazy: (n, ctx) => {
    const first = ctx.arg(n[0])
    const look = matrix(ctx.arg(n[1]))
    const ret = matrix(ctx.arg(n[2]))
    const mode = n[4] ? Math.trunc(toNumber(scalar(ctx.arg(n[4])))) : 0
    const reverse = n[5] ? toNumber(scalar(ctx.arg(n[5]))) < 0 : false
    const vertical = look.cols === 1
    const vec = look.values()
    const find = (value: Scalar): Val => {
      const idx = xlookupIndex(vec, value, mode, reverse)
      if (idx < 0) {
        if (n[3]) return ctx.arg(n[3])
        throw new FormulaError('NA')
      }
      return vertical ? ret.row(idx) : ret.col(idx)
    }
    // =XLOOKUP(D2:D5; …) — поиск каждого значения, результат разливается
    if (isArr(first)) {
      return zipCells([first], ([x]) => {
        if (x instanceof FormulaError) return x
        return one(find(x))
      })
    }
    return find(scalar(first))
  }},
  {name: 'MATCH', category: 'lookup', syntax: 'MATCH(lookup_value, lookup_array, [match_type])', apply: a => {
    const value = scalar(a[0])
    const vec = matrix(a[1]).values()
    const type = int(a, 2, 1)
    const idx = lookupIndex(vec, value, type)
    if (idx < 0) throw new FormulaError('NA')
    return idx + 1
  }},
  {name: 'XMATCH', category: 'lookup', syntax: 'XMATCH(lookup_value, lookup_array, [match_mode], [search_mode])', apply: a => {
    const idx = xlookupIndex(matrix(a[1]).values(), scalar(a[0]), int(a, 2, 0), num(a, 3, 1) < 0)
    if (idx < 0) throw new FormulaError('NA')
    return idx + 1
  }},
  {name: 'INDEX', category: 'lookup', syntax: 'INDEX(array, row_num, [column_num])', apply: a => {
    const m = matrix(a[0])
    let r = int(a, 1, 0)
    let c = int(a, 2, 0)
    // одномерный диапазон: INDEX(A1:A10; 3) или INDEX(A1:E1; 3)
    if (m.rows === 1 && a[2] === undefined) {
      c = r
      r = 1
    }
    if (r < 0 || c < 0 || r > m.rows || c > m.cols) throw new FormulaError('REF')
    if (r === 0 && c === 0) return m
    if (r === 0) return m.col(c - 1)
    if (c === 0) return m.cols === 1 ? m.get(r - 1, 0) : m.row(r - 1)
    return m.get(r - 1, c - 1)
  }},
  {name: 'LOOKUP', category: 'lookup', syntax: 'LOOKUP(lookup_value, lookup_vector, [result_vector])', apply: a => {
    const vec = matrix(a[1])
    const look = vec.cols === 1 || vec.rows >= vec.cols ? vec.col(0) : vec.row(0)
    const idx = lookupIndex(look.values(), scalar(a[0]), 1)
    if (idx < 0) throw new FormulaError('NA')
    if (a[2] !== undefined) return matrix(a[2]).values()[idx] ?? new FormulaError('NA')
    return vec.cols === 1 || vec.rows >= vec.cols
      ? vec.get(idx, vec.cols - 1)
      : vec.get(vec.rows - 1, idx)
  }},
  {name: 'ROW', category: 'lookup', syntax: 'ROW([reference])', lazy: (n, ctx) => {
    if (!n[0]) return ctx.row + 1
    const v = ctx.arg(n[0])
    if (!(v instanceof Matrix) || !v.ref) throw new FormulaError('VALUE')
    return v.ref.r1 + 1
  }},
  {name: 'COLUMN', category: 'lookup', syntax: 'COLUMN([reference])', lazy: (n, ctx) => {
    if (!n[0]) return ctx.col + 1
    const v = ctx.arg(n[0])
    if (!(v instanceof Matrix) || !v.ref) throw new FormulaError('VALUE')
    return v.ref.c1 + 1
  }},
  {name: 'ROWS', category: 'lookup', syntax: 'ROWS(array)', apply: a => matrix(a[0]).rows},
  {name: 'COLUMNS', category: 'lookup', syntax: 'COLUMNS(array)', apply: a => matrix(a[0]).cols},
  {name: 'OFFSET', category: 'lookup', syntax: 'OFFSET(reference, rows, cols, [height], [width])', apply: (a, ctx) => {
    const m = a[0]
    if (!(m instanceof Matrix) || !m.ref) throw new FormulaError('VALUE')
    const r1 = m.ref.r1 + int(a, 1)
    const c1 = m.ref.c1 + int(a, 2)
    const h = int(a, 3, m.rows)
    const w = int(a, 4, m.cols)
    if (r1 < 0 || c1 < 0 || h < 1 || w < 1) throw new FormulaError('REF')
    return ctx.ev.rangeMatrix(m.ref.sheet, r1, c1, r1 + h - 1, c1 + w - 1)
  }},
  {name: 'INDIRECT', category: 'lookup', syntax: 'INDIRECT(ref_text)', apply: (a, ctx) => {
    const text = str(a, 0)
    if (!/^('?[^']*'?!)?\$?[A-Za-z]{1,3}\$?\d+(:\$?[A-Za-z]{1,3}\$?\d+)?$/.test(text.trim())) {
      throw new FormulaError('REF')
    }
    return ctx.ev.expression(text, ctx.sheet, ctx.row, ctx.col)
  }},
  {name: 'TRANSPOSE', category: 'lookup', syntax: 'TRANSPOSE(array)', apply: a => {
    const m = matrix(a[0]).toArray()
    return Matrix.of(m[0] ? m[0].map((_, c) => m.map(r => r[c])) : [])
  }},
  {name: 'UNIQUE', category: 'lookup', syntax: 'UNIQUE(array, [by_col], [exactly_once])', apply: a => {
    const byCol = bool(a, 1, false)
    const once = bool(a, 2, false)
    let rows = matrix(a[0]).toArray()
    if (byCol) rows = transpose(rows)
    const counts = new Map<string, number>()
    const keyOf = (line: CellValue[]) => line.map(v =>
      v instanceof FormulaError ? v.text : `${typeof v}:${String(v).toLowerCase()}`).join('\u0001')
    for (const line of rows) counts.set(keyOf(line), (counts.get(keyOf(line)) || 0) + 1)
    const seen = new Set<string>()
    const out: CellValue[][] = []
    for (const line of rows) {
      const k = keyOf(line)
      if (seen.has(k) || (once && counts.get(k)! > 1)) continue
      seen.add(k)
      out.push(line)
    }
    if (!out.length) throw new FormulaError('CALC', 'Empty result')
    return Matrix.of(byCol ? transpose(out) : out)
  }},
  {name: 'SORT', category: 'lookup', syntax: 'SORT(array, [sort_index], [sort_order])', apply: a => {
    const rows = matrix(a[0]).toArray()
    const idx = int(a, 1, 1) - 1
    const ord = int(a, 2, 1) < 0 ? -1 : 1
    rows.sort((x, y) => ignoreErr(() => compareValues(x[idx], y[idx]), 0) * ord)
    return Matrix.of(rows)
  }},
  {name: 'FILTER', category: 'lookup', syntax: 'FILTER(array, include, [if_empty])', apply: a => {
    const rows = matrix(a[0]).toArray()
    const inc = matrix(a[1]).values()
    const out = rows.filter((_, i) => ignoreErr(() => toBoolean(inc[i] ?? false), false))
    if (!out.length) {
      if (a[2] !== undefined) return a[2]
      throw new FormulaError('NA', 'Empty filter')
    }
    return Matrix.of(out)
  }},
  {name: 'SEQUENCE', category: 'lookup', syntax: 'SEQUENCE(rows, [columns], [start], [step])', apply: a => {
    const rows = int(a, 0)
    const cols = int(a, 1, 1)
    const start = num(a, 2, 1)
    const step = num(a, 3, 1)
    if (rows < 1 || cols < 1) throw new FormulaError('CALC')
    if (rows * cols > 1000000) throw new FormulaError('NUM')
    const out: CellValue[][] = []
    for (let r = 0; r < rows; r++) {
      out.push(Array.from({length: cols}, (_, c) => start + (r * cols + c) * step))
    }
    return Matrix.of(out)
  }},
  {name: 'RANDARRAY', category: 'math', syntax: 'RANDARRAY([rows], [columns], [min], [max], [integer])', apply: a => {
    const rows = int(a, 0, 1)
    const cols = int(a, 1, 1)
    const min = num(a, 2, 0)
    const max = num(a, 3, 1)
    const whole = bool(a, 4, false)
    if (rows < 1 || cols < 1 || min > max) throw new FormulaError('VALUE')
    const gen = () => whole
      ? Math.floor(Math.random() * (Math.floor(max) - Math.ceil(min) + 1)) + Math.ceil(min)
      : min + Math.random() * (max - min)
    return Matrix.of(Array.from({length: rows}, () => Array.from({length: cols}, gen)))
  }},
  {name: 'SORTBY', category: 'lookup', syntax: 'SORTBY(array, by_array1, [sort_order1], …)', apply: a => {
    const rows = matrix(a[0]).toArray()
    const keys: Array<{vals: CellValue[]; ord: number}> = []
    for (let i = 1; i < a.length; i += 2) {
      const by = matrix(a[i])
      const vals = by.cols === 1 ? by.col(0).values() : by.row(0).values()
      if (vals.length !== rows.length) throw new FormulaError('VALUE')
      keys.push({vals, ord: a[i + 1] !== undefined && int(a, i + 1, 1) < 0 ? -1 : 1})
    }
    const idx = rows.map((_, i) => i)
    idx.sort((x, y) => {
      for (const k of keys) {
        const d = ignoreErr(() => compareValues(k.vals[x], k.vals[y]), 0)
        if (d) return d * k.ord
      }
      return x - y
    })
    return Matrix.of(idx.map(i => rows[i]))
  }},
  {name: 'VSTACK', category: 'lookup', syntax: 'VSTACK(array1, [array2], …)', apply: a => {
    const parts = a.map(v => matrix(v).toArray())
    const width = Math.max(...parts.map(p => (p[0] ? p[0].length : 0)))
    const out: CellValue[][] = []
    for (const p of parts) {
      for (const line of p) out.push(padLine(line, width))
    }
    return Matrix.of(out)
  }},
  {name: 'HSTACK', category: 'lookup', syntax: 'HSTACK(array1, [array2], …)', apply: a => {
    const parts = a.map(v => matrix(v).toArray())
    const height = Math.max(...parts.map(p => p.length))
    const out: CellValue[][] = []
    for (let r = 0; r < height; r++) {
      const line: CellValue[] = []
      for (const p of parts) {
        const w = p[0] ? p[0].length : 0
        line.push(...(p[r] ? padLine(p[r], w) : padLine([], w)))
      }
      out.push(line)
    }
    return Matrix.of(out)
  }},
  {name: 'TOCOL', category: 'lookup', syntax: 'TOCOL(array, [ignore], [scan_by_column])', apply: a => {
    return Matrix.of(flatten(a).map(v => [v]))
  }},
  {name: 'TOROW', category: 'lookup', syntax: 'TOROW(array, [ignore], [scan_by_column])', apply: a => {
    return Matrix.of([flatten(a)])
  }},
  {name: 'TAKE', category: 'lookup', syntax: 'TAKE(array, rows, [columns])', apply: a => {
    let rows = matrix(a[0]).toArray()
    const r = a[1] === undefined || a[1] === '' ? rows.length : int(a, 1)
    rows = r >= 0 ? rows.slice(0, r) : rows.slice(Math.max(0, rows.length + r))
    if (a[2] !== undefined && a[2] !== '') {
      const c = int(a, 2)
      rows = rows.map(line => (c >= 0 ? line.slice(0, c) : line.slice(Math.max(0, line.length + c))))
    }
    if (!rows.length || !rows[0].length) throw new FormulaError('CALC')
    return Matrix.of(rows)
  }},
  {name: 'DROP', category: 'lookup', syntax: 'DROP(array, rows, [columns])', apply: a => {
    let rows = matrix(a[0]).toArray()
    const r = int(a, 1, 0)
    rows = r >= 0 ? rows.slice(r) : rows.slice(0, Math.max(0, rows.length + r))
    if (a[2] !== undefined && a[2] !== '') {
      const c = int(a, 2)
      rows = rows.map(line => (c >= 0 ? line.slice(c) : line.slice(0, Math.max(0, line.length + c))))
    }
    if (!rows.length || !rows[0].length) throw new FormulaError('CALC')
    return Matrix.of(rows)
  }},
  {name: 'CHOOSECOLS', category: 'lookup', syntax: 'CHOOSECOLS(array, col_num1, [col_num2], …)', apply: a => {
    const rows = matrix(a[0]).toArray()
    const w = rows[0] ? rows[0].length : 0
    const pick = a.slice(1).map((_, i) => {
      const n = int(a, i + 1)
      const k = n < 0 ? w + n : n - 1
      if (n === 0 || k < 0 || k >= w) throw new FormulaError('VALUE')
      return k
    })
    return Matrix.of(rows.map(line => pick.map(k => line[k])))
  }},
  {name: 'CHOOSEROWS', category: 'lookup', syntax: 'CHOOSEROWS(array, row_num1, [row_num2], …)', apply: a => {
    const rows = matrix(a[0]).toArray()
    return Matrix.of(a.slice(1).map((_, i) => {
      const n = int(a, i + 1)
      const k = n < 0 ? rows.length + n : n - 1
      if (n === 0 || k < 0 || k >= rows.length) throw new FormulaError('VALUE')
      return rows[k]
    }))
  }},
  {name: 'TEXTSPLIT', category: 'text', syntax: 'TEXTSPLIT(text, col_delimiter, [row_delimiter], [ignore_empty])', apply: a => {
    const text = str(a, 0)
    const colDel = str(a, 1)
    const rowDel = a[2] === undefined || a[2] === '' ? '' : str(a, 2)
    const ignore = bool(a, 3, false)
    const split = (t: string, d: string) => (d ? t.split(d) : [t])
    let lines = split(text, rowDel).map(line => split(line, colDel))
    if (ignore) lines = lines.map(l => l.filter(x => x !== '')).filter(l => l.length)
    const width = Math.max(1, ...lines.map(l => l.length))
    return Matrix.of(lines.map(l => padLine(l, width)))
  }},

  // ===== Информационные =====
  {name: 'ISBLANK', category: 'info', syntax: 'ISBLANK(value)', lazy: (n, ctx) => tryArg(ctx, n[0]) === null},
  {name: 'ISNUMBER', category: 'info', syntax: 'ISNUMBER(value)', lazy: (n, ctx) => typeof tryArg(ctx, n[0]) === 'number'},
  {name: 'ISTEXT', category: 'info', syntax: 'ISTEXT(value)', lazy: (n, ctx) => typeof tryArg(ctx, n[0]) === 'string'},
  {name: 'ISNONTEXT', category: 'info', syntax: 'ISNONTEXT(value)', lazy: (n, ctx) => typeof tryArg(ctx, n[0]) !== 'string'},
  {name: 'ISLOGICAL', category: 'info', syntax: 'ISLOGICAL(value)', lazy: (n, ctx) => typeof tryArg(ctx, n[0]) === 'boolean'},
  {name: 'ISERROR', category: 'info', syntax: 'ISERROR(value)', lazy: (n, ctx) => isErr(tryArg(ctx, n[0]))},
  {name: 'ISERR', category: 'info', syntax: 'ISERR(value)', lazy: (n, ctx) => {
    const v = tryArg(ctx, n[0])
    return v instanceof FormulaError && v.code !== 'NA'
  }},
  {name: 'ISNA', category: 'info', syntax: 'ISNA(value)', lazy: (n, ctx) => {
    const v = tryArg(ctx, n[0])
    return v instanceof FormulaError && v.code === 'NA'
  }},
  {name: 'ISEVEN', category: 'info', syntax: 'ISEVEN(number)', apply: a => Math.trunc(num(a, 0)) % 2 === 0},
  {name: 'ISODD', category: 'info', syntax: 'ISODD(number)', apply: a => Math.abs(Math.trunc(num(a, 0)) % 2) === 1},
  {name: 'NA', category: 'info', syntax: 'NA()', apply: () => {
    throw new FormulaError('NA')
  }},
  {name: 'N', category: 'info', syntax: 'N(value)', apply: a => {
    const v = scalar(a[0])
    return typeof v === 'number' ? v : v === true ? 1 : 0
  }},
  {name: 'TYPE', category: 'info', syntax: 'TYPE(value)', lazy: (n, ctx) => {
    const v = tryArg(ctx, n[0])
    if (v instanceof Matrix) return 64
    if (v instanceof FormulaError) return 16
    if (typeof v === 'number' || v === null) return 1
    if (typeof v === 'string') return 2
    return 4
  }},

  // ===== Финансовые =====
  {name: 'PMT', category: 'finance', syntax: 'PMT(rate, nper, pv, [fv], [type])', apply: a => pmt(num(a, 0), num(a, 1), num(a, 2), num(a, 3, 0), num(a, 4, 0))},
  {name: 'FV', category: 'finance', syntax: 'FV(rate, nper, pmt, [pv], [type])', apply: a => {
    const rate = num(a, 0)
    const n = num(a, 1)
    const p = num(a, 2)
    const pv = num(a, 3, 0)
    const type = num(a, 4, 0)
    if (rate === 0) return -(pv + p * n)
    const f = Math.pow(1 + rate, n)
    return -(pv * f + p * (1 + rate * type) * (f - 1) / rate)
  }},
  {name: 'PV', category: 'finance', syntax: 'PV(rate, nper, pmt, [fv], [type])', apply: a => {
    const rate = num(a, 0)
    const n = num(a, 1)
    const p = num(a, 2)
    const fv = num(a, 3, 0)
    const type = num(a, 4, 0)
    if (rate === 0) return -(fv + p * n)
    const f = Math.pow(1 + rate, n)
    return -(fv + p * (1 + rate * type) * (f - 1) / rate) / f
  }},
  {name: 'NPER', category: 'finance', syntax: 'NPER(rate, pmt, pv, [fv], [type])', apply: a => {
    const rate = num(a, 0)
    const p = num(a, 1)
    const pv = num(a, 2)
    const fv = num(a, 3, 0)
    const type = num(a, 4, 0)
    if (rate === 0) return -(pv + fv) / p
    const z = p * (1 + rate * type) / rate
    return Math.log((z - fv) / (z + pv)) / Math.log(1 + rate)
  }},
  {name: 'NPV', category: 'finance', syntax: 'NPV(rate, value1, …)', apply: a => {
    const rate = num(a, 0)
    return nums(a.slice(1)).reduce((s, v, i) => s + v / Math.pow(1 + rate, i + 1), 0)
  }},
  {name: 'IRR', category: 'finance', syntax: 'IRR(values, [guess])', apply: a => {
    const cf = nums([a[0]])
    let r = num(a, 1, 0.1)
    for (let it = 0; it < 100; it++) {
      let f = 0
      let df = 0
      cf.forEach((c, i) => {
        f += c / Math.pow(1 + r, i)
        df -= i * c / Math.pow(1 + r, i + 1)
      })
      if (df === 0) break
      const next = r - f / df
      if (Math.abs(next - r) < 1e-10) return next
      r = next
    }
    throw new FormulaError('NUM')
  }}
])

// синонимы современных имён Excel
const ALIASES: Record<string, string> = {
  'STDEV.S': 'STDEV', 'STDEV.P': 'STDEVP', 'VAR.S': 'VAR', 'VAR.P': 'VARP',
  'MODE.SNGL': 'MODE', 'RANK.EQ': 'RANK', 'PERCENTILE.INC': 'PERCENTILE',
  'QUARTILE.INC': 'QUARTILE', 'CEILING.PRECISE': 'CEILING.MATH', 'FLOOR.PRECISE': 'FLOOR.MATH'
}
// функции, результат которых может разлиться по соседним ячейкам
const ARRAY_ALWAYS = ['SEQUENCE', 'RANDARRAY', 'TEXTSPLIT', 'OFFSET', 'INDIRECT', 'MAP', 'SCAN',
  'BYROW', 'BYCOL', 'MAKEARRAY']
const ARRAY_ARGS = ['IF', 'IFS', 'IFERROR', 'IFNA', 'CHOOSE', 'SWITCH', 'INDEX', 'XLOOKUP',
  'LET', 'LAMBDA', 'REDUCE',
  'TRANSPOSE', 'UNIQUE', 'SORT', 'SORTBY', 'FILTER', 'VSTACK', 'HSTACK', 'TOCOL', 'TOROW',
  'TAKE', 'DROP', 'CHOOSECOLS', 'CHOOSEROWS']
for (const n of ARRAY_ALWAYS) if (FUNCTIONS[n]) FUNCTIONS[n].array = 'always'
for (const n of ARRAY_ARGS) if (FUNCTIONS[n]) FUNCTIONS[n].array = 'args'

// скалярные функции, которые поднимаются на массив целиком (=LEN(A1:A3), =ROUND(B2:B9*1.2;0))
export const LIFT_ALL = [
  'ABS', 'SIGN', 'SQRT', 'POWER', 'EXP', 'LN', 'LOG', 'LOG10', 'MOD', 'QUOTIENT', 'INT', 'TRUNC',
  'ROUND', 'ROUNDUP', 'ROUNDDOWN', 'MROUND', 'CEILING', 'CEILING.MATH', 'FLOOR', 'FLOOR.MATH',
  'EVEN', 'ODD', 'RANDBETWEEN', 'DEGREES', 'RADIANS', 'SIN', 'COS', 'TAN', 'ASIN', 'ACOS', 'ATAN',
  'ATAN2', 'FACT', 'COMBIN', 'NOT',
  'LEN', 'UPPER', 'LOWER', 'PROPER', 'TRIM', 'CLEAN', 'LEFT', 'RIGHT', 'MID', 'REPT', 'EXACT',
  'FIND', 'SEARCH', 'SUBSTITUTE', 'REPLACE', 'TEXTBEFORE', 'TEXTAFTER', 'TEXT', 'VALUE',
  'NUMBERVALUE', 'FIXED', 'CHAR', 'UNICHAR', 'CODE', 'T', 'CONCATENATE',
  'DATE', 'TIME', 'DATEVALUE', 'TIMEVALUE', 'YEAR', 'MONTH', 'DAY', 'HOUR', 'MINUTE', 'SECOND',
  'WEEKDAY', 'WEEKNUM', 'ISOWEEKNUM', 'EDATE', 'EOMONTH', 'DAYS', 'DATEDIF', 'YEARFRAC',
  'ISBLANK', 'ISNUMBER', 'ISTEXT', 'ISNONTEXT', 'ISLOGICAL', 'ISERROR', 'ISERR', 'ISNA', 'ISEVEN',
  'ISODD', 'N', 'PMT', 'FV', 'PV', 'NPER'
]
// функции с диапазонами, у которых поднимаются только скалярные аргументы
export const LIFT_SOME: Record<string, number[] | ((i: number) => boolean)> = {
  COUNTIF: [1], SUMIF: [1], AVERAGEIF: [1], LARGE: [1], SMALL: [1], PERCENTILE: [1], QUARTILE: [1],
  RANK: [0], VLOOKUP: [0, 2], HLOOKUP: [0, 2], MATCH: [0], XMATCH: [0], XLOOKUP: [0],
  NETWORKDAYS: [0, 1], WORKDAY: [0, 1], TEXTJOIN: [],
  COUNTIFS: i => i % 2 === 1, SUMIFS: i => i > 0 && i % 2 === 0, AVERAGEIFS: i => i > 0 && i % 2 === 0,
  MINIFS: i => i > 0 && i % 2 === 0, MAXIFS: i => i > 0 && i % 2 === 0
}
for (const n of LIFT_ALL) if (FUNCTIONS[n]) FUNCTIONS[n].lift = 'all'
for (const [n, spec] of Object.entries(LIFT_SOME)) if (FUNCTIONS[n] && (typeof spec === 'function' || spec.length)) FUNCTIONS[n].lift = spec

for (const [alias, target] of Object.entries(ALIASES)) {
  FUNCTIONS[alias] = {...FUNCTIONS[target], name: alias}
}

/** Список для панели функций (без синонимов-алиасов). */
export const FUNCTION_LIST: FormulaFunction[] = Object.values(FUNCTIONS)
    .filter(f => !(f.name in ALIASES) && f.name !== 'AVG')
    .sort((a, b) => a.name.localeCompare(b.name))
