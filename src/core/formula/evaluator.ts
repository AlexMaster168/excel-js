// Вычислитель формул поверх AST. Поддерживает:
//  - ссылки на другие листы (Лист2!A1, 'Мой лист'!A1:B5), открытые диапазоны A:A, 1:1;
//  - массивы и поэлементные операции (SUMPRODUCT((A1:A5>2)*B1:B5));
//  - ошибки как значения (IFERROR, ISERROR), ленивые IF/IFS/CHOOSE/AND/OR;
//  - мемоизацию: каждая ячейка в рамках одного вычислителя считается один раз.

import {parseFormula, OPEN_END} from '@core/formula/parser'
import type {Node} from '@core/formula/parser'
import {FUNCTIONS} from '@core/formula/functions'
import type {FormulaFunction} from '@core/formula/functions'
import {Matrix} from '@core/formula/matrix'
import type {Val} from '@core/formula/matrix'
import {
  FormulaError,
  LambdaValue,
  compareValues,
  formatValue,
  rawToValue,
  toNumber,
  toText
} from '@core/formula/values'
import type {CellValue, FormulaValue, Scalar} from '@core/formula/values'

/** Источник сырых значений одного листа (совместимый API). */
export interface FormulaContext {
  getRaw(id: string): string | undefined
}

/** Источник данных книги для вычислителя. */
export interface WorkbookSource {
  /** Индекс листа по имени (без учёта регистра) или -1. */
  sheetIndex(name: string): number
  raw(sheet: number, row: number, col: number): string | undefined
  /** Заполненная область листа (для обрезки A:A). */
  size(sheet: number): {rows: number; cols: number}
  /** Формула именованного диапазона/константы (без '='), если имя определено. */
  name?(name: string): string | undefined
  /** Все ячейки-формулы листа (для поиска разливающихся формул). */
  formulas?(sheet: number): Array<[number, number, string]>
}

/** Предел разлива: больше ячеек — #SPILL! (защита от =A:A на миллион строк). */
const MAX_SPILL_CELLS = 200000

interface SpillSlot {
  key: string
  i: number
  j: number
}

/** Диапазон листа (0-based, включительно). */
export interface SpillRange {
  r1: number
  c1: number
  r2: number
  c2: number
}

/** Область видимости LET/LAMBDA: имя (в верхнем регистре) -> значение. */
class Scope {
  readonly vars = new Map<string, Val>()
  readonly omitted = new Set<string>()
  constructor(readonly parent: Scope | null) {}

  lookup(name: string): Val | undefined {
    for (let s: Scope | null = this; s; s = s.parent) {
      if (s.vars.has(name)) return s.vars.get(name)
    }
    return undefined
  }

  isOmitted(name: string): boolean {
    for (let s: Scope | null = this; s; s = s.parent) {
      if (s.vars.has(name)) return s.omitted.has(name)
    }
    return false
  }
}

/** Глубина рекурсии лямбд (именованная лямбда может вызывать саму себя). */
const MAX_LAMBDA_DEPTH = 300

type LiftSpec = 'all' | number[] | ((i: number) => boolean)

/** Поднимается ли функция на массив по аргументу i. */
export function liftsArg(fn: {lift?: LiftSpec}, i: number): boolean {
  const l = fn.lift
  if (!l) return false
  if (l === 'all') return true
  return Array.isArray(l) ? l.includes(i) : l(i)
}

/**
 * «Подъём» скалярной функции на массив, как в Excel 365: =LEN(A1:A3) разливается
 * в три значения. Массивы в скалярных позициях растягиваются друг к другу (1xN, Nx1).
 */
function liftCall(fn: FormulaFunction, args: Val[], ctx: CallContext): Matrix | null {
  let rows = 0
  let cols = 0
  for (let i = 0; i < args.length; i++) {
    const a = args[i]
    if (a instanceof Matrix && a.rows * a.cols > 1 && liftsArg(fn, i)) {
      rows = Math.max(rows, a.rows)
      cols = Math.max(cols, a.cols)
    }
  }
  if (!rows) return null
  const pick = (a: Val, r: number, c: number): Val => {
    if (!(a instanceof Matrix)) return a
    const rr = a.rows === 1 ? 0 : r
    const cc = a.cols === 1 ? 0 : c
    return rr < a.rows && cc < a.cols ? a.get(rr, cc) : new FormulaError('NA')
  }
  const out: CellValue[][] = []
  for (let r = 0; r < rows; r++) {
    const line: CellValue[] = []
    for (let c = 0; c < cols; c++) {
      const one = args.map((a, i) => (liftsArg(fn, i) && a instanceof Matrix && a.rows * a.cols > 1 ? pick(a, r, c) : a))
      try {
        const v = fn.apply!(one, ctx)
        line.push(v instanceof Matrix ? (v.rows && v.cols ? v.get(0, 0) : new FormulaError('CALC')) : v)
      } catch (e) {
        if (!(e instanceof FormulaError)) throw e
        line.push(e)
      }
    }
    out.push(line)
  }
  return Matrix.of(out)
}

/** Может ли выражение вернуть массив (кандидат на разлив). */
export function mayReturnArray(node: Node, names?: (n: string) => string | undefined, depth = 0): boolean {
  if (depth > 20) return false
  switch (node.k) {
    case 'range':
    case 'array':
    case 'spill':
      return true
    case 'un':
    case 'pct':
      return mayReturnArray(node.a, names, depth + 1)
    case 'bin':
      return mayReturnArray(node.a, names, depth + 1) || mayReturnArray(node.b, names, depth + 1)
    case 'name': {
      const body = names?.(node.name)
      if (body === undefined) return false
      try {
        return mayReturnArray(parseFormula(body), names, depth + 1)
      } catch {
        return false
      }
    }
    case 'invoke':
      return true
    case 'call': {
      const fn = FUNCTIONS[node.name]
      // вызов именованной лямбды: результат заранее неизвестен
      if (!fn) return names?.(node.name) !== undefined
      if (fn.lift && node.args.some((a, i) => liftsArg(fn, i) && mayReturnArray(a, names, depth + 1))) return true
      if (!fn.array) return false
      if (fn.array === 'always') return true
      return node.args.some(a => mayReturnArray(a, names, depth + 1))
    }
    default:
      return false
  }
}

/** Контекст вызова функции: ленивые аргументы и доступ к вычислителю. */
export interface CallContext {
  ev: Evaluator
  sheet: number
  /** Ячейка, в которой считается формула (для ROW()/COLUMN() без аргументов). */
  row: number
  col: number
  /** Вычислить узел-аргумент. */
  arg(node: Node): Val
}

export class Evaluator {
  private memo = new Map<string, CellValue>()
  private visiting = new Set<string>()
  private sizes = new Map<number, {rows: number; cols: number}>()
  /** Разлитые ячейки: лист -> "r:c" -> якорь и смещение. */
  private spills = new Map<number, Map<string, SpillSlot>>()
  /** Значения разлива по ключу якоря. */
  private anchors = new Map<string, CellValue[][]>()
  /** Очередь непросчитанных кандидатов на разлив по листам. */
  private queue = new Map<number, {list: Array<[number, number]>; pos: number}>()
  private names = new Set<string>()
  /** Текущая область LET/LAMBDA (null — на уровне ячейки). */
  private scope: Scope | null = null
  private depth = 0

  constructor(readonly src: WorkbookSource) {}

  /** Значение ячейки (с вычислением формулы). */
  cell(sheet: number, row: number, col: number): CellValue {
    const key = `${sheet}:${row}:${col}`
    const hit = this.memo.get(key)
    if (hit !== undefined || this.memo.has(key)) {
      return hit as CellValue
    }
    const raw = this.src.raw(sheet, row, col)
    if (raw == null || raw === '') {
      // пустая ячейка может быть частью разлитого массива
      const v = this.spilledValue(sheet, row, col)
      this.memo.set(key, v)
      return v
    }
    if (!raw.startsWith('=')) {
      const v = rawToValue(raw)
      this.memo.set(key, v)
      return v
    }
    if (this.visiting.has(key)) {
      return new FormulaError('CIRC', 'Circular reference')
    }
    const body = raw.slice(1)
    if (body.trim() === '') {
      this.memo.set(key, null)
      return null
    }
    this.visiting.add(key)
    let result: CellValue
    // переменные LET вызывающей формулы в другой ячейке не видны
    const outer = this.scope
    this.scope = null
    try {
      const v = this.evalNode(parseFormula(body), sheet, row, col)
      if (v instanceof Matrix && (v.rows > 1 || v.cols > 1)) {
        result = this.placeSpill(sheet, row, col, v)
      } else {
        result = v instanceof Matrix ? (v.rows && v.cols ? v.get(0, 0) : new FormulaError('CALC')) : v
      }
      // формула, ссылающаяся на пустую ячейку, показывает 0 (как в Excel)
      if (result === null) result = 0
    } catch (e) {
      result = e instanceof FormulaError ? e : new FormulaError('ERROR', String(e))
    } finally {
      this.visiting.delete(key)
      this.scope = outer
    }
    // циклическую ссылку не кэшируем внутри цикла — иначе «застрянет» частичный результат
    this.memo.set(key, result)
    return result
  }

  // ---------------- разлив динамических массивов ----------------

  private spillMap(sheet: number): Map<string, SpillSlot> {
    let m = this.spills.get(sheet)
    if (!m) {
      m = new Map()
      this.spills.set(sheet, m)
    }
    return m
  }

  /** Раскладывает массив-результат по соседним ячейкам или возвращает #SPILL!. */
  private placeSpill(sheet: number, row: number, col: number, m: Matrix): CellValue {
    const key = `${sheet}:${row}:${col}`
    if (m.rows * m.cols > MAX_SPILL_CELLS) return new FormulaError('SPILL', 'Spill range is too big')
    const map = this.spillMap(sheet)
    for (let i = 0; i < m.rows; i++) {
      for (let j = 0; j < m.cols; j++) {
        if (!i && !j) continue
        const raw = this.src.raw(sheet, row + i, col + j)
        if (raw != null && raw !== '') return new FormulaError('SPILL', 'Spill range is not empty')
        const occ = map.get(`${row + i}:${col + j}`)
        if (occ && occ.key !== key) return new FormulaError('SPILL', 'Spill ranges overlap')
      }
    }
    const data = m.toArray().map(line => line.map(v => (v === null ? 0 : v)))
    for (let i = 0; i < m.rows; i++) {
      for (let j = 0; j < m.cols; j++) {
        if (!i && !j) continue
        map.set(`${row + i}:${col + j}`, {key, i, j})
        // пустая ячейка могла уже попасть в кэш как blank
        this.memo.delete(`${sheet}:${row + i}:${col + j}`)
      }
    }
    this.anchors.set(key, data)
    return data[0][0]
  }

  /** Формулы листа, которые могут разлиться (по строкам сверху вниз). */
  private candidates(sheet: number): Array<[number, number]> {
    const list: Array<[number, number]> = []
    const names = this.src.name ? (n: string) => this.src.name!(n) : undefined
    for (const [r, c, raw] of this.src.formulas?.(sheet) || []) {
      try {
        if (mayReturnArray(parseFormula(raw.slice(1)), names)) list.push([r, c])
      } catch {
        // синтаксическая ошибка — не разливается
      }
    }
    return list.sort((a, b) => a[0] - b[0] || a[1] - b[1])
  }

  /** Значение пустой ячейки: из разлива формулы выше/левее или blank. */
  private spilledValue(sheet: number, row: number, col: number): CellValue {
    const slot = this.slotOf(sheet, row, col)
    if (!slot) return null
    return this.anchors.get(slot.key)?.[slot.i]?.[slot.j] ?? null
  }

  private slotOf(sheet: number, row: number, col: number): SpillSlot | undefined {
    const id = `${row}:${col}`
    const map = this.spillMap(sheet)
    let hit = map.get(id)
    if (hit) return hit
    let q = this.queue.get(sheet)
    if (!q) {
      q = {list: this.candidates(sheet), pos: 0}
      this.queue.set(sheet, q)
    }
    // досчитываем кандидатов выше-левее, пока ячейка не найдётся
    for (let k = q.pos; k < q.list.length && !hit; k++) {
      const [r, c] = q.list[k]
      if (r > row) break
      const key = `${sheet}:${r}:${c}`
      if (c <= col && !this.memo.has(key) && !this.visiting.has(key)) this.cell(sheet, r, c)
      // pos — граница, до которой все кандидаты уже посчитаны
      if (k === q.pos && this.memo.has(key)) q.pos++
      hit = map.get(id)
    }
    return hit
  }

  /** Якорь разлива, которому принадлежит ячейка (не сам якорь), или null. */
  spillAnchorOf(sheet: number, row: number, col: number): {row: number; col: number} | null {
    const raw = this.src.raw(sheet, row, col)
    if (raw != null && raw !== '') return null
    const slot = this.slotOf(sheet, row, col)
    if (!slot) return null
    return {row: row - slot.i, col: col - slot.j}
  }

  /** Диапазон разлива формулы в ячейке-якоре (или null, если не разливается). */
  spillRangeOf(sheet: number, row: number, col: number): SpillRange | null {
    this.cell(sheet, row, col)
    const data = this.anchors.get(`${sheet}:${row}:${col}`)
    if (!data) return null
    return {r1: row, c1: col, r2: row + data.length - 1, c2: col + (data[0]?.length || 1) - 1}
  }

  /** Вычисляет произвольное выражение в контексте ячейки (sheet,row,col). */
  expression(body: string, sheet = 0, row = 0, col = 0): Val {
    return this.evalNode(parseFormula(body), sheet, row, col)
  }

  sheetSize(sheet: number): {rows: number; cols: number} {
    let s = this.sizes.get(sheet)
    if (!s) {
      s = this.src.size(sheet)
      this.sizes.set(sheet, s)
    }
    return s
  }

  private resolveSheet(name: string | undefined, current: number): number {
    if (name === undefined) {
      return current
    }
    const idx = this.src.sheetIndex(name)
    if (idx < 0) {
      throw new FormulaError('REF', `No sheet ${name}`)
    }
    return idx
  }

  /** Матрица-ссылка на диапазон (значения тянутся лениво). */
  rangeMatrix(sheet: number, r1: number, c1: number, r2: number, c2: number): Matrix {
    if (r2 >= OPEN_END || c2 >= 16383) {
      const size = this.sheetSize(sheet)
      if (r2 >= OPEN_END) r2 = Math.max(r1, size.rows - 1)
      if (c2 >= 16383) c2 = Math.max(c1, size.cols - 1)
    }
    return Matrix.ref(this, sheet, r1, c1, r2, c2)
  }

  evalNode(node: Node, sheet: number, row: number, col: number): Val {
    switch (node.k) {
      case 'num': return node.v
      case 'str': return node.v
      case 'bool': return node.v
      case 'err': throw node.code
      case 'ref': {
        const s = this.resolveSheet(node.sheet, sheet)
        return Matrix.ref(this, s, node.row, node.col, node.row, node.col)
      }
      case 'range': {
        const s = this.resolveSheet(node.sheet, sheet)
        return this.rangeMatrix(s, node.r1, node.c1, node.r2, node.c2)
      }
      case 'name': {
        if (this.scope) {
          const local = this.scope.lookup(node.name.toUpperCase())
          if (local !== undefined) return local
        }
        const body = this.src.name?.(node.name)
        if (body === undefined) {
          throw new FormulaError('NAME', `Unknown name: ${node.name}`)
        }
        const up = node.name.toUpperCase()
        if (this.names.has(up)) throw new FormulaError('CIRC', `Circular name ${node.name}`)
        this.names.add(up)
        const outer = this.scope
        this.scope = null
        try {
          return this.evalNode(parseFormula(body), sheet, row, col)
        } finally {
          this.names.delete(up)
          this.scope = outer
        }
      }
      case 'spill': {
        const s = this.resolveSheet(node.sheet, sheet)
        const v = this.cell(s, node.row, node.col)
        const rg = this.anchors.has(`${s}:${node.row}:${node.col}`)
          ? this.spillRangeOf(s, node.row, node.col)
          : null
        if (!rg) {
          if (v instanceof FormulaError) throw v
          throw new FormulaError('REF', 'No spill range')
        }
        return Matrix.ref(this, s, rg.r1, rg.c1, rg.r2, rg.c2)
      }
      case 'ii': {
        const v = this.evalNode(node.a, sheet, row, col)
        if (!(v instanceof Matrix)) return v
        if (v.rows === 1 && v.cols === 1) return v.get(0, 0)
        if (v.ref) {
          const g = v.ref
          if (g.c1 === g.c2 && row >= g.r1 && row <= g.r2) return v.get(row - g.r1, 0)
          if (g.r1 === g.r2 && col >= g.c1 && col <= g.c2) return v.get(0, col - g.c1)
          throw new FormulaError('VALUE', 'No intersection')
        }
        return v.rows && v.cols ? v.get(0, 0) : new FormulaError('CALC')
      }
      case 'array': {
        const data = node.rows.map(r => r.map(n => scalarOf(this.evalNode(n, sheet, row, col))))
        return Matrix.of(data)
      }
      case 'un': {
        const v = this.evalNode(node.a, sheet, row, col)
        return node.op === '-' ? map1(v, x => -toNumber(x)) : map1(v, x => toNumber(x))
      }
      case 'pct':
        return map1(this.evalNode(node.a, sheet, row, col), x => toNumber(x) / 100)
      case 'bin': {
        const a = this.evalNode(node.a, sheet, row, col)
        const b = this.evalNode(node.b, sheet, row, col)
        return map2(a, b, binOp(node.op))
      }
      case 'invoke': {
        const f = this.evalNode(node.fn, sheet, row, col)
        if (!(f instanceof LambdaValue)) throw f instanceof FormulaError ? f : new FormulaError('VALUE', 'Not a function')
        return this.invoke(f, this.evalArgs(node.args, sheet, row, col), sheet, row, col, node.args)
      }
      case 'call': {
        const fn = FUNCTIONS[node.name]
        if (!fn) {
          // переменная LET или именованный диапазон, содержащие LAMBDA
          let f = this.scope?.lookup(node.name)
          if (f === undefined && this.src.name?.(node.name) !== undefined) {
            f = this.evalNode({k: 'name', name: node.name}, sheet, row, col)
          }
          if (f instanceof LambdaValue) return this.invoke(f, this.evalArgs(node.args, sheet, row, col), sheet, row, col, node.args)
          throw new FormulaError('NAME', `Unknown function: ${node.name}`)
        }
        const ctx: CallContext = {
          ev: this, sheet, row, col,
          arg: n => this.evalNode(n, sheet, row, col)
        }
        if (fn.lazy) {
          return fn.lazy(node.args, ctx)
        }
        const args = this.evalArgs(node.args, sheet, row, col)
        if (fn.lift) {
          const lifted = liftCall(fn, args, ctx)
          if (lifted) return lifted
        }
        return fn.apply!(args, ctx)
      }
    }
  }

  private evalArgs(nodes: Node[], sheet: number, row: number, col: number): Val[] {
    return nodes.map(n => {
      try {
        return this.evalNode(n, sheet, row, col)
      } catch (e) {
        if (e instanceof FormulaError) return e
        throw e
      }
    })
  }

  // ---------------- LET / LAMBDA ----------------

  /** Выполняет f в новой области; bind добавляет в неё переменную. */
  withScope<T>(f: (bind: (name: string, v: Val) => void) => T): T {
    const outer = this.scope
    const sc = new Scope(outer)
    this.scope = sc
    try {
      return f((name, v) => {
        sc.vars.set(name.toUpperCase(), v)
      })
    } finally {
      this.scope = outer
    }
  }

  /** Лямбда-значение с замыканием на текущую область. */
  lambda(params: string[], body: Node): LambdaValue {
    return new LambdaValue(params.map(p => p.toUpperCase()), body, this.scope)
  }

  /** Пропущен ли параметр лямбды (ISOMITTED). */
  isOmitted(name: string): boolean {
    return !!this.scope?.isOmitted(name.toUpperCase())
  }

  /**
   * Вызов лямбды в контексте ячейки (sheet,row,col). nodes — узлы аргументов,
   * чтобы отличить пропущенный аргумент f(1,) от пустой строки.
   */
  invoke(f: LambdaValue, args: Val[], sheet: number, row: number, col: number, nodes?: Node[]): Val {
    if (args.length > f.params.length) throw new FormulaError('VALUE', 'Too many arguments')
    if (this.depth >= MAX_LAMBDA_DEPTH) throw new FormulaError('NUM', 'Recursion is too deep')
    const sc = new Scope(f.scope as Scope | null)
    f.params.forEach((p, i) => {
      const n = nodes?.[i]
      const missing = i >= args.length || (n?.k === 'str' && n.v === '' && args[i] === '')
      sc.vars.set(p, missing ? '' : args[i])
      if (missing) sc.omitted.add(p)
    })
    const outer = this.scope
    this.scope = sc
    this.depth++
    try {
      return this.evalNode(f.body as Node, sheet, row, col)
    } finally {
      this.depth--
      this.scope = outer
    }
  }
}

/** Скаляр из значения (матрица -> левый верхний элемент; ошибка бросается). */
export function scalarOf(v: Val): Scalar {
  const x = v instanceof Matrix ? v.get(0, 0) : v
  if (x instanceof FormulaError) throw x
  return x
}

function map1(v: Val, f: (x: CellValue) => CellValue): Val {
  if (v instanceof Matrix) {
    return v.map(x => {
      try {
        return f(x)
      } catch (e) {
        if (e instanceof FormulaError) return e
        throw e
      }
    })
  }
  return f(v) as Val
}

/** Поэлементная операция с «растягиванием» скаляра и 1xN/Nx1 как в Excel. */
function map2(a: Val, b: Val, f: (x: CellValue, y: CellValue) => CellValue): Val {
  if (!(a instanceof Matrix) && !(b instanceof Matrix)) {
    return f(a, b) as Val
  }
  const ma = a instanceof Matrix ? a : Matrix.of([[a]])
  const mb = b instanceof Matrix ? b : Matrix.of([[b]])
  // обе 1x1 — это просто ссылки на ячейки, результат скалярный
  if (ma.rows === 1 && ma.cols === 1 && mb.rows === 1 && mb.cols === 1) {
    return f(ma.get(0, 0), mb.get(0, 0)) as Val
  }
  const rows = Math.max(ma.rows, mb.rows)
  const cols = Math.max(ma.cols, mb.cols)
  const pick = (m: Matrix, r: number, c: number): CellValue => {
    const rr = m.rows === 1 ? 0 : r
    const cc = m.cols === 1 ? 0 : c
    return rr < m.rows && cc < m.cols ? m.get(rr, cc) : new FormulaError('NA')
  }
  const out: CellValue[][] = []
  for (let r = 0; r < rows; r++) {
    const line: CellValue[] = []
    for (let c = 0; c < cols; c++) {
      try {
        line.push(f(pick(ma, r, c), pick(mb, r, c)))
      } catch (e) {
        if (!(e instanceof FormulaError)) throw e
        line.push(e)
      }
    }
    out.push(line)
  }
  return Matrix.of(out)
}

function binOp(op: string): (x: CellValue, y: CellValue) => CellValue {
  switch (op) {
    case '+': return (x, y) => toNumber(x) + toNumber(y)
    case '-': return (x, y) => toNumber(x) - toNumber(y)
    case '*': return (x, y) => toNumber(x) * toNumber(y)
    case '/': return (x, y) => {
      const a = toNumber(x)
      const d = toNumber(y)
      if (d === 0) throw new FormulaError('DIV/0', 'Division by zero')
      return a / d
    }
    case '^': return (x, y) => {
      const r = Math.pow(toNumber(x), toNumber(y))
      if (!isFinite(r)) throw new FormulaError('NUM')
      return r
    }
    case '&': return (x, y) => toText(x) + toText(y)
    case '=': return (x, y) => compareValues(x, y) === 0
    case '<>': return (x, y) => compareValues(x, y) !== 0
    case '<': return (x, y) => compareValues(x, y) < 0
    case '>': return (x, y) => compareValues(x, y) > 0
    case '<=': return (x, y) => compareValues(x, y) <= 0
    case '>=': return (x, y) => compareValues(x, y) >= 0
    default: return () => {
      throw new FormulaError('ERROR', `Unknown operator ${op}`)
    }
  }
}

// --- адаптеры ---

/** Источник для одного листа из старого контекста {getRaw}. */
function singleSheetSource(ctx: FormulaContext): WorkbookSource {
  return {
    sheetIndex: () => -1,
    raw: (_s, r, c) => ctx.getRaw(`${r}:${c}`),
    size: () => ({rows: 1000, cols: 100})
  }
}

/** Данные листа в формате стора. */
export interface SheetLike {
  name: string
  dataState: Record<string, string>
}

/** Именованный диапазон или константа книги. */
export interface NameLike {
  name: string
  /** Формула без '=' (например "Лист1!$A$1:$A$10" или "0.2"). */
  ref: string
}

/** Источник для книги (массив листов из стора). */
export function workbookSource(sheets: SheetLike[], names: NameLike[] = []): WorkbookSource {
  const byName = new Map(names.map(n => [n.name.toUpperCase(), n.ref]))
  return {
    name: n => byName.get(n.toUpperCase()),
    formulas(s) {
      const out: Array<[number, number, string]> = []
      const data = sheets[s]?.dataState || {}
      for (const id of Object.keys(data)) {
        const raw = data[id]
        if (raw && raw.charCodeAt(0) === 61) {
          const i = id.indexOf(':')
          out.push([+id.slice(0, i), +id.slice(i + 1), raw])
        }
      }
      return out
    },
    sheetIndex(name) {
      const low = name.toLowerCase()
      return sheets.findIndex(s => s.name.toLowerCase() === low)
    },
    raw: (s, r, c) => sheets[s]?.dataState[`${r}:${c}`],
    size(s) {
      let rows = 0
      let cols = 0
      for (const id of Object.keys(sheets[s]?.dataState || {})) {
        const i = id.indexOf(':')
        const r = +id.slice(0, i)
        const c = +id.slice(i + 1)
        if (r + 1 > rows) rows = r + 1
        if (c + 1 > cols) cols = c + 1
      }
      return {rows, cols}
    }
  }
}

/** Вычислитель для всей книги. */
export function createEvaluator(sheets: SheetLike[], names?: NameLike[]): Evaluator {
  return new Evaluator(workbookSource(sheets, names))
}

const ctxEvaluators = new WeakMap<FormulaContext, Evaluator>()

function evaluatorFor(ctx: FormulaContext): Evaluator {
  let ev = ctxEvaluators.get(ctx)
  if (!ev) {
    ev = new Evaluator(singleSheetSource(ctx))
    ctxEvaluators.set(ctx, ev)
  }
  return ev
}

/** Вычисляет выражение (без '=') в контексте одного листа. Бросает FormulaError. */
export function evaluate(expr: string, ctx: FormulaContext): FormulaValue {
  const v = new Evaluator(singleSheetSource(ctx)).expression(expr)
  const s = scalarOf(v)
  return s === null ? 0 : s
}

/**
 * Отображаемое значение ячейки по id "row:col" (формат «Общий»).
 * Внимание: результаты кэшируются на объекте ctx — создавайте новый ctx после изменения данных.
 */
export function evaluateCell(id: string, ctx: FormulaContext): string {
  const raw = ctx.getRaw(id)
  if (raw == null || raw === '') {
    return ''
  }
  if (!raw.startsWith('=')) {
    return raw
  }
  const [r, c] = id.split(':').map(Number)
  return formatValue(evaluatorFor(ctx).cell(0, r, c))
}
