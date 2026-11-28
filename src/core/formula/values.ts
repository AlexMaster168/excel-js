// Значения формул, ошибки и приведения типов (как в Excel).

/** Скалярное значение. null — пустая ячейка (blank), это не то же самое, что "". */
export type Scalar = number | string | boolean | null

/** Совместимый тип результата формулы (без blank). */
export type FormulaValue = number | string | boolean

export type ErrCode =
  | 'ERROR' | 'DIV/0' | 'CIRC' | 'REF' | 'NAME' | 'VALUE' | 'NA' | 'NUM' | 'NULL' | 'SPILL' | 'CALC'

const ERR_TEXT: Record<ErrCode, string> = {
  'ERROR': '#ERROR!',
  'DIV/0': '#DIV/0!',
  'CIRC': '#CIRC!',
  'REF': '#REF!',
  'NAME': '#NAME?',
  'VALUE': '#VALUE!',
  'NA': '#N/A',
  'NUM': '#NUM!',
  'NULL': '#NULL!',
  'SPILL': '#SPILL!',
  'CALC': '#CALC!'
}

/** Ошибка формулы. Бросается при вычислении и хранится как значение в диапазонах. */
export class FormulaError extends Error {
  code: ErrCode
  constructor(code: ErrCode, message = '') {
    super(message || ERR_TEXT[code])
    this.name = 'FormulaError'
    this.code = code
  }

  get text(): string {
    return ERR_TEXT[this.code]
  }
}

/**
 * Функция LAMBDA как значение. Наследует ошибку #CALC!: если лямбда попала в ячейку
 * без вызова, Excel показывает именно #CALC!.
 */
export class LambdaValue extends FormulaError {
  constructor(
    /** Имена параметров (в верхнем регистре). */
    readonly params: string[],
    /** Тело (узел AST). */
    readonly body: unknown,
    /** Замыкание: область видимости LET/LAMBDA, где лямбда создана. */
    readonly scope: unknown
  ) {
    super('CALC', 'Lambda value')
  }
}

/** Значение ячейки: скаляр или ошибка. */
export type CellValue = Scalar | FormulaError

/** Текст ошибки -> код (для чтения ошибок из файлов и литералов #N/A в формулах). */
export function errorFromText(text: string): FormulaError | null {
  const up = text.trim().toUpperCase()
  for (const code of Object.keys(ERR_TEXT) as ErrCode[]) {
    if (ERR_TEXT[code] === up) {
      return new FormulaError(code)
    }
  }
  return null
}

export function isError(v: unknown): v is FormulaError {
  return v instanceof FormulaError
}

export function errToString(e: unknown): string {
  return e instanceof FormulaError ? e.text : '#ERROR!'
}

// --- даты: серийные номера Excel (1 = 01.01.1900, система 1900 с «ошибкой» 29.02.1900) ---

const EPOCH = Date.UTC(1899, 11, 30)
const DAY = 86400000

export function dateToSerial(y: number, m: number, d: number, h = 0, mi = 0, s = 0): number {
  return (Date.UTC(y, m - 1, d, h, mi, s) - EPOCH) / DAY
}

/** Серийный номер -> части даты (UTC, без часовых поясов). */
export function serialToParts(serial: number): {
  y: number; m: number; d: number; h: number; mi: number; s: number; ms: number; dow: number
} {
  const t = Math.round((serial * DAY + EPOCH) / 1) // миллисекунды
  // округляем до миллисекунды, чтобы 0.9999999 часа не превращалось в 59:59
  const date = new Date(Math.round(t / 1000) * 1000)
  return {
    y: date.getUTCFullYear(),
    m: date.getUTCMonth() + 1,
    d: date.getUTCDate(),
    h: date.getUTCHours(),
    mi: date.getUTCMinutes(),
    s: date.getUTCSeconds(),
    ms: 0,
    dow: date.getUTCDay()
  }
}

export function todaySerial(): number {
  const n = new Date()
  return dateToSerial(n.getFullYear(), n.getMonth() + 1, n.getDate())
}

export function nowSerial(): number {
  const n = new Date()
  return dateToSerial(n.getFullYear(), n.getMonth() + 1, n.getDate(),
      n.getHours(), n.getMinutes(), n.getSeconds())
}

function validDate(y: number, m: number, d: number): boolean {
  const dt = new Date(Date.UTC(y, m - 1, d))
  return dt.getUTCFullYear() === y && dt.getUTCMonth() === m - 1 && dt.getUTCDate() === d
}

let slashOrder: 'dmy' | 'mdy' = 'dmy'

/** Порядок частей для дат через слеш (1/5/2024): EN — месяц/день, RU/UK — день/месяц. */
export function setDateInputOrder(order: 'dmy' | 'mdy'): void {
  slashOrder = order
}

const SLASH = /^(\d{1,2})\/(\d{1,2})\/(\d{4})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/
const DMY = /^(\d{1,2})\.(\d{1,2})\.(\d{4})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/
const ISO = /^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{1,2}):(\d{2})(?::(\d{2}))?)?$/
const TIME = /^(\d{1,2}):(\d{2})(?::(\d{2}))?$/

/** "05.01.2024", "2024-01-05", "14:30", "05.01.2024 14:30" -> серийный номер, иначе null. */
export function parseDateText(text: string): number | null {
  const t = text.trim()
  let m = DMY.exec(t)
  if (m) {
    const [d, mo, y] = [+m[1], +m[2], +m[3]]
    if (!validDate(y, mo, d)) return null
    return dateToSerial(y, mo, d, +(m[4] || 0), +(m[5] || 0), +(m[6] || 0))
  }
  m = SLASH.exec(t)
  if (m) {
    const [a, b, y] = [+m[1], +m[2], +m[3]]
    const [d, mo] = slashOrder === 'mdy' ? [b, a] : [a, b]
    if (!validDate(y, mo, d)) return null
    return dateToSerial(y, mo, d, +(m[4] || 0), +(m[5] || 0), +(m[6] || 0))
  }
  m = ISO.exec(t)
  if (m) {
    const [y, mo, d] = [+m[1], +m[2], +m[3]]
    if (!validDate(y, mo, d)) return null
    return dateToSerial(y, mo, d, +(m[4] || 0), +(m[5] || 0), +(m[6] || 0))
  }
  m = TIME.exec(t)
  if (m && +m[1] < 24 && +m[2] < 60) {
    return (+m[1] * 3600 + +m[2] * 60 + +(m[3] || 0)) / 86400
  }
  return null
}

/** Вид даты, который распознал parseDateText (для автоформата). */
export function dateTextKind(text: string): 'date' | 'datetime' | 'time' | null {
  const t = text.trim()
  const m = DMY.exec(t) || ISO.exec(t) || SLASH.exec(t)
  if (m) {
    return m[4] ? 'datetime' : 'date'
  }
  return TIME.test(t) ? 'time' : null
}

const NUM = /^[-+]?(\d+\.?\d*|\.\d+)(e[-+]?\d+)?$/i
const NUM_COMMA = /^[-+]?\d+,\d+$/
const NUM_GROUPED = /^[-+]?\d{1,3}([   ]\d{3})+([.,]\d+)?$/

/** Число из введённого текста ("1.5", "1,5", "1 234,5", "15%") или null. */
export function parseNumberText(text: string): number | null {
  let t = text.trim()
  if (t === '') return null
  let percent = false
  if (t.endsWith('%')) {
    percent = true
    t = t.slice(0, -1).trim()
  }
  let n: number | null = null
  if (NUM.test(t)) {
    n = Number(t)
  } else if (NUM_COMMA.test(t)) {
    n = Number(t.replace(',', '.'))
  } else if (NUM_GROUPED.test(t)) {
    n = Number(t.replace(/[   ]/g, '').replace(',', '.'))
  }
  if (n === null || Number.isNaN(n)) return null
  return percent ? n / 100 : n
}

/**
 * Сырой текст ячейки -> значение. Числа, проценты, даты и TRUE/FALSE распознаются,
 * как при вводе в Excel; остальное — текст.
 */
export function rawToValue(raw: string | undefined | null): CellValue {
  if (raw == null || raw === '') {
    return null
  }
  const n = parseNumberText(raw)
  if (n !== null) {
    return n
  }
  const d = parseDateText(raw)
  if (d !== null) {
    return d
  }
  const up = raw.trim().toUpperCase()
  if (up === 'TRUE' || up === 'ИСТИНА') return true
  if (up === 'FALSE' || up === 'ЛОЖЬ') return false
  if (raw.startsWith('#')) {
    const err = errorFromText(raw)
    if (err) return err
  }
  // ведущий апостроф — принудительный текст, как в Excel
  return raw.startsWith("'") ? raw.slice(1) : raw
}

// --- приведения ---

/** Приводит значение к числу. Нечисловой текст -> #VALUE!. */
export function toNumber(v: CellValue): number {
  if (v instanceof FormulaError) throw v
  if (v === null) return 0
  if (typeof v === 'number') return v
  if (typeof v === 'boolean') return v ? 1 : 0
  if (v.trim() === '') return 0
  const n = parseNumberText(v)
  if (n !== null) return n
  const d = parseDateText(v)
  if (d !== null) return d
  throw new FormulaError('VALUE', `Not a number: "${v}"`)
}

export function toText(v: CellValue): string {
  if (v instanceof FormulaError) throw v
  if (v === null) return ''
  if (typeof v === 'string') return v
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'
  return formatGeneral(v)
}

export function toBoolean(v: CellValue): boolean {
  if (v instanceof FormulaError) throw v
  if (v === null) return false
  if (typeof v === 'boolean') return v
  if (typeof v === 'number') return v !== 0
  const s = v.trim().toUpperCase()
  if (s === 'TRUE') return true
  if (s === 'FALSE' || s === '') return false
  throw new FormulaError('VALUE', `Not a boolean: "${v}"`)
}

/** Порядок типов при сравнении как в Excel: числа < текст < логические. */
function typeRank(v: Scalar): number {
  if (v === null || typeof v === 'number') return 0
  if (typeof v === 'string') return 1
  return 2
}

/** Сравнение двух значений: <0, 0, >0. Текст — без учёта регистра. */
export function compareValues(a: CellValue, b: CellValue): number {
  if (a instanceof FormulaError) throw a
  if (b instanceof FormulaError) throw b
  // пустая ячейка сравнивается как 0 с числом и как "" с текстом
  if (a === null) a = typeof b === 'string' ? '' : typeof b === 'boolean' ? false : 0
  if (b === null) b = typeof a === 'string' ? '' : typeof a === 'boolean' ? false : 0
  const ra = typeRank(a)
  const rb = typeRank(b)
  if (ra !== rb) return ra - rb
  if (typeof a === 'number' && typeof b === 'number') return a - b
  if (typeof a === 'boolean' && typeof b === 'boolean') return (a ? 1 : 0) - (b ? 1 : 0)
  const sa = String(a).toLowerCase()
  const sb = String(b).toLowerCase()
  return sa < sb ? -1 : sa > sb ? 1 : 0
}

/** Число в формате «Общий»: до 10 знаков после точки, без артефактов 0.1+0.2. */
export function formatGeneral(v: number): string {
  if (!isFinite(v)) return '#NUM!'
  if (v !== 0 && (Math.abs(v) >= 1e15 || Math.abs(v) < 1e-9)) {
    return v.toExponential(5).replace(/\.?0+e/, 'E').replace('E+', 'E+').toUpperCase()
  }
  const r = Math.round((v + (v >= 0 ? Number.EPSILON : -Number.EPSILON)) * 1e10) / 1e10
  return String(r === 0 ? 0 : r)
}

/** Отображение результата формулы (формат «Общий»). */
export function formatValue(v: CellValue): string {
  if (v instanceof FormulaError) return v.text
  if (v === null) return ''
  if (typeof v === 'boolean') return v ? 'TRUE' : 'FALSE'
  if (typeof v === 'number') return formatGeneral(v)
  return v
}
