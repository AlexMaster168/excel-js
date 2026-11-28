// Токенайзер + парсер формул в AST (рекурсивный спуск, приоритеты Excel).
// AST кэшируется по тексту формулы — одна и та же формула разбирается один раз.

import {lettersToCol} from '@core/formula/cellRef'
import {FormulaError, errorFromText} from '@core/formula/values'

export type Node =
  | {k: 'num'; v: number}
  | {k: 'str'; v: string}
  | {k: 'bool'; v: boolean}
  | {k: 'err'; code: FormulaError}
  | {k: 'ref'; sheet?: string; row: number; col: number}
  | {k: 'range'; sheet?: string; r1: number; c1: number; r2: number; c2: number}
  | {k: 'un'; op: '-' | '+'; a: Node}
  | {k: 'pct'; a: Node}
  | {k: 'bin'; op: string; a: Node; b: Node}
  | {k: 'call'; name: string; args: Node[]}
  | {k: 'name'; name: string}
  | {k: 'array'; rows: Node[][]}
  /** A1# — весь разлитый массив формулы из A1. */
  | {k: 'spill'; sheet?: string; row: number; col: number}
  /** @x — неявное пересечение (одно значение вместо массива). */
  | {k: 'ii'; a: Node}
  /** Вызов значения-лямбды: LAMBDA(x, x+1)(5), f(3) для f из LET. */
  | {k: 'invoke'; fn: Node; args: Node[]}

type TokenType =
  | 'NUMBER' | 'STRING' | 'REF' | 'NAME' | 'OP' | 'ERROR'
  | 'LPAREN' | 'RPAREN' | 'SEP' | 'LBRACE' | 'RBRACE' | 'ROWSEP'

interface Token {
  type: TokenType
  value: string
  sheet?: string
}

/** Бесконечный конец открытого диапазона (A:A, 1:1). Обрезается по размеру листа. */
export const OPEN_END = 1048575

// ссылка: [Лист!]A1, $A$1, A1:B2, A:A, 1:3 (диапазон собирается в парсере)
const CELL = /^\$?([A-Za-z]{1,3})\$?(\d+)/
const COLS = /^\$?([A-Za-z]{1,3}):\$?([A-Za-z]{1,3})(?![A-Za-z0-9(])/
const ROWS = /^\$?(\d+):\$?(\d+)(?![0-9.])/

function tokenize(input: string): Token[] {
  const tokens: Token[] = []
  let i = 0
  const prevAllowsOperand = () => {
    const p = tokens[tokens.length - 1]
    return !p || p.type === 'OP' || p.type === 'LPAREN' || p.type === 'SEP' ||
      p.type === 'LBRACE' || p.type === 'ROWSEP'
  }
  while (i < input.length) {
    const ch = input[i]
    if (ch === ' ' || ch === '\t' || ch === '\n' || ch === '\r' || ch === ' ') {
      i++
      continue
    }
    const rest = input.slice(i)

    // имя листа: 'Лист 1'!A1 или Лист1!A1
    let sheet: string | undefined
    let m: RegExpExecArray | null
    if (ch === "'") {
      let j = i + 1
      let name = ''
      while (j < input.length) {
        if (input[j] === "'" && input[j + 1] === "'") {
          name += "'"
          j += 2
        } else if (input[j] === "'") {
          break
        } else {
          name += input[j++]
        }
      }
      if (input[j + 1] !== '!') {
        throw new FormulaError('ERROR', 'Bad sheet reference')
      }
      sheet = name
      i = j + 2
    } else if ((m = /^([A-Za-zА-Яа-яЁёІіЇїЄєҐґ_][\wА-Яа-яЁёІіЇїЄєҐґ.]*)!/.exec(rest))) {
      sheet = m[1]
      i += m[0].length
    }
    if (sheet !== undefined) {
      const after = input.slice(i)
      const cm = COLS.exec(after) || ROWS.exec(after) || CELL.exec(after)
      if (!cm) {
        if (after.startsWith('#REF!')) {
          tokens.push({type: 'ERROR', value: '#REF!'})
          i += 5
          continue
        }
        throw new FormulaError('REF', 'Bad reference after sheet name')
      }
      tokens.push({type: 'REF', value: cm[0], sheet})
      i += cm[0].length
      continue
    }

    if (ch === '"') {
      let j = i + 1
      let s = ''
      while (j < input.length) {
        if (input[j] === '"' && input[j + 1] === '"') {
          s += '"'
          j += 2
        } else if (input[j] === '"') {
          break
        } else {
          s += input[j++]
        }
      }
      if (j >= input.length) {
        throw new FormulaError('ERROR', 'Unterminated string')
      }
      tokens.push({type: 'STRING', value: s})
      i = j + 1
      continue
    }
    if (ch === '#' && tokens[tokens.length - 1]?.type === 'REF' &&
      !/^#(NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|CIRC!|ERROR!|SPILL!|CALC!)/i.test(rest)) {
      // A1# — ссылка на разлитый массив
      tokens.push({type: 'OP', value: '#'})
      i++
      continue
    }
    if (ch === '@') {
      tokens.push({type: 'OP', value: '@'})
      i++
      continue
    }
    if (ch === '#') {
      const em = /^#(NULL!|DIV\/0!|VALUE!|REF!|NAME\?|NUM!|N\/A|CIRC!|ERROR!|SPILL!|CALC!)/i.exec(rest)
      if (!em) {
        throw new FormulaError('ERROR', 'Bad error literal')
      }
      tokens.push({type: 'ERROR', value: em[0]})
      i += em[0].length
      continue
    }
    // диапазоны столбцов/строк до чисел и имён: A:A, 1:3
    if ((m = COLS.exec(rest)) || (m = ROWS.exec(rest))) {
      if (prevAllowsOperand()) {
        tokens.push({type: 'REF', value: m[0]})
        i += m[0].length
        continue
      }
    }
    if ((ch >= '0' && ch <= '9') || (ch === '.' && /\d/.test(input[i + 1] || ''))) {
      const nm = /^(\d+\.?\d*|\.\d+)(e[-+]?\d+)?/i.exec(rest)!
      tokens.push({type: 'NUMBER', value: nm[0]})
      i += nm[0].length
      continue
    }
    if (/[A-Za-zА-Яа-яЁёІіЇїЄєҐґ_$\\]/.test(ch)) {
      const cm = CELL.exec(rest)
      // A1 — ссылка, если дальше не продолжается имя (LOG10( — функция)
      if (cm && !/[A-Za-z0-9_.(]/.test(rest[cm[0].length] || '')) {
        tokens.push({type: 'REF', value: cm[0]})
        i += cm[0].length
        continue
      }
      const nm = /^[A-Za-zА-Яа-яЁёІіЇїЄєҐґ_$\\][\wА-Яа-яЁёІіЇїЄєҐґ.$]*/.exec(rest)!
      tokens.push({type: 'NAME', value: nm[0]})
      i += nm[0].length
      continue
    }
    if (ch === '(') { tokens.push({type: 'LPAREN', value: ch}); i++; continue }
    if (ch === ')') { tokens.push({type: 'RPAREN', value: ch}); i++; continue }
    if (ch === '{') { tokens.push({type: 'LBRACE', value: ch}); i++; continue }
    if (ch === '}') { tokens.push({type: 'RBRACE', value: ch}); i++; continue }
    if (ch === ',' || ch === ';') {
      // внутри {..} ';' — разделитель строк массива
      const depth = tokens.filter(t => t.type === 'LBRACE').length -
        tokens.filter(t => t.type === 'RBRACE').length
      tokens.push({type: depth > 0 && ch === ';' ? 'ROWSEP' : 'SEP', value: ch})
      i++
      continue
    }
    if (ch === ':') { tokens.push({type: 'OP', value: ':'}); i++; continue }
    const two = input.slice(i, i + 2)
    if (two === '<=' || two === '>=' || two === '<>') {
      tokens.push({type: 'OP', value: two})
      i += 2
      continue
    }
    if ('+-*/^%&=<>'.includes(ch)) {
      tokens.push({type: 'OP', value: ch})
      i++
      continue
    }
    throw new FormulaError('ERROR', `Unexpected character: ${ch}`)
  }
  return tokens
}

/** Разбор текста ссылки ("$A$1", "A:C", "2:5") в узел. */
function refNode(text: string, sheet?: string): Node {
  let m = COLS.exec(text)
  if (m && m[0] === text) {
    const a = lettersToCol(m[1])
    const b = lettersToCol(m[2])
    return {k: 'range', sheet, r1: 0, c1: Math.min(a, b), r2: OPEN_END, c2: Math.max(a, b)}
  }
  m = ROWS.exec(text)
  if (m && m[0] === text) {
    const a = +m[1] - 1
    const b = +m[2] - 1
    if (a < 0 || b < 0) throw new FormulaError('REF')
    return {k: 'range', sheet, r1: Math.min(a, b), c1: 0, r2: Math.max(a, b), c2: 16383}
  }
  m = CELL.exec(text)
  if (!m) throw new FormulaError('REF', 'Bad reference')
  const row = +m[2] - 1
  if (row < 0) throw new FormulaError('REF', 'Bad reference')
  return {k: 'ref', sheet, row, col: lettersToCol(m[1])}
}

class Parser {
  private pos = 0
  constructor(private readonly tokens: Token[]) {}

  parse(): Node {
    if (!this.tokens.length) {
      throw new FormulaError('ERROR', 'Empty formula')
    }
    const node = this.comparison()
    if (this.pos < this.tokens.length) {
      throw new FormulaError('ERROR', 'Unexpected trailing tokens')
    }
    return node
  }

  private peek(o = 0): Token | undefined {
    return this.tokens[this.pos + o]
  }

  private isOp(...ops: string[]): boolean {
    const t = this.peek()
    return !!t && t.type === 'OP' && ops.includes(t.value)
  }

  private comparison(): Node {
    let a = this.concat()
    while (this.isOp('=', '<>', '<', '>', '<=', '>=')) {
      const op = this.tokens[this.pos++].value
      a = {k: 'bin', op, a, b: this.concat()}
    }
    return a
  }

  private concat(): Node {
    let a = this.additive()
    while (this.isOp('&')) {
      this.pos++
      a = {k: 'bin', op: '&', a, b: this.additive()}
    }
    return a
  }

  private additive(): Node {
    let a = this.multiplicative()
    while (this.isOp('+', '-')) {
      const op = this.tokens[this.pos++].value
      a = {k: 'bin', op, a, b: this.multiplicative()}
    }
    return a
  }

  private multiplicative(): Node {
    let a = this.power()
    while (this.isOp('*', '/')) {
      const op = this.tokens[this.pos++].value
      a = {k: 'bin', op, a, b: this.power()}
    }
    return a
  }

  // как в Excel: -2^2 = 4 (унарный минус сильнее степени), степень лево-ассоциативна
  private power(): Node {
    let a = this.unary()
    while (this.isOp('^')) {
      this.pos++
      a = {k: 'bin', op: '^', a, b: this.unary()}
    }
    return a
  }

  private unary(): Node {
    if (this.isOp('-', '+')) {
      const op = this.tokens[this.pos++].value as '-' | '+'
      return {k: 'un', op, a: this.unary()}
    }
    if (this.isOp('@')) {
      this.pos++
      return {k: 'ii', a: this.unary()}
    }
    return this.postfix()
  }

  private postfix(): Node {
    let a = this.rangeOp()
    // (лямбда)(аргументы) — ")(" в обычной формуле не встречается
    while (this.peek()?.type === 'LPAREN' && (a.k === 'call' || a.k === 'invoke' || this.tokens[this.pos - 1]?.type === 'RPAREN')) {
      this.pos++
      a = {k: 'invoke', fn: a, args: this.argList()}
    }
    if (this.isOp('#')) {
      this.pos++
      if (a.k !== 'ref') throw new FormulaError('REF', 'Bad spill reference')
      a = {k: 'spill', sheet: a.sheet, row: a.row, col: a.col}
    }
    while (this.isOp('%')) {
      this.pos++
      a = {k: 'pct', a}
    }
    return a
  }

  // A1:B2 — оператор диапазона между двумя ссылками
  private rangeOp(): Node {
    const a = this.primary()
    if (this.isOp(':')) {
      this.pos++
      const b = this.primary()
      if (a.k !== 'ref' || b.k !== 'ref') {
        throw new FormulaError('REF', 'Bad range')
      }
      return {
        k: 'range',
        sheet: a.sheet,
        r1: Math.min(a.row, b.row), c1: Math.min(a.col, b.col),
        r2: Math.max(a.row, b.row), c2: Math.max(a.col, b.col)
      }
    }
    return a
  }

  private primary(): Node {
    const t = this.peek()
    if (!t) {
      throw new FormulaError('ERROR', 'Unexpected end of formula')
    }
    switch (t.type) {
      case 'NUMBER':
        this.pos++
        return {k: 'num', v: parseFloat(t.value)}
      case 'STRING':
        this.pos++
        return {k: 'str', v: t.value}
      case 'ERROR':
        this.pos++
        return {k: 'err', code: errorFromText(t.value) ?? new FormulaError('ERROR')}
      case 'REF':
        this.pos++
        return refNode(t.value, t.sheet)
      case 'LPAREN': {
        this.pos++
        const v = this.comparison()
        if (this.peek()?.type !== 'RPAREN') {
          throw new FormulaError('ERROR', 'Expected )')
        }
        this.pos++
        return v
      }
      case 'LBRACE':
        return this.arrayLiteral()
      case 'NAME': {
        if (this.peek(1)?.type === 'LPAREN') {
          return this.call()
        }
        this.pos++
        const up = t.value.toUpperCase()
        if (up === 'TRUE') return {k: 'bool', v: true}
        if (up === 'FALSE') return {k: 'bool', v: false}
        // _xlpm.x — параметр LET/LAMBDA в файлах Excel
        return {k: 'name', name: t.value.replace(/^_xlpm\./i, '')}
      }
      default:
        throw new FormulaError('ERROR', `Unexpected token: ${t.value}`)
    }
  }

  private arrayLiteral(): Node {
    this.pos++ // {
    const rows: Node[][] = [[]]
    for (;;) {
      rows[rows.length - 1].push(this.unary())
      const t = this.peek()
      if (!t) throw new FormulaError('ERROR', 'Expected }')
      this.pos++
      if (t.type === 'RBRACE') break
      if (t.type === 'ROWSEP') rows.push([])
      else if (t.type !== 'SEP') throw new FormulaError('ERROR', 'Bad array')
    }
    return {k: 'array', rows}
  }

  private call(): Node {
    // имена вида _xlfn.XLOOKUP / _xlws.SORT приходят из файлов Excel
    const name = this.tokens[this.pos].value.toUpperCase().replace(/^(_XL(FN|WS|PM)\.)+/, '')
    this.pos += 2
    const args = this.argList()
    if (name === 'ANCHORARRAY' && args.length === 1 && args[0].k === 'ref') {
      return {k: 'spill', sheet: args[0].sheet, row: args[0].row, col: args[0].col}
    }
    if (name === 'SINGLE' && args.length === 1) {
      return {k: 'ii', a: args[0]}
    }
    return {k: 'call', name, args}
  }

  /** Аргументы после уже съеденной '(' до ')' включительно. */
  private argList(): Node[] {
    const args: Node[] = []
    if (this.peek()?.type !== 'RPAREN') {
      for (;;) {
        // пустой аргумент: IF(A1;;1)
        const t = this.peek()
        if (t && (t.type === 'SEP' || t.type === 'RPAREN')) {
          args.push({k: 'str', v: ''})
        } else {
          args.push(this.comparison())
        }
        if (this.peek()?.type === 'SEP') {
          this.pos++
          continue
        }
        break
      }
    }
    if (this.peek()?.type !== 'RPAREN') {
      throw new FormulaError('ERROR', 'Expected )')
    }
    this.pos++
    return args
  }
}

const cache = new Map<string, Node | FormulaError>()
const CACHE_LIMIT = 20000

/** Разбирает тело формулы (без '='). Ошибки синтаксиса бросаются как FormulaError. */
export function parseFormula(body: string): Node {
  let hit = cache.get(body)
  if (hit === undefined) {
    try {
      hit = new Parser(tokenize(body)).parse()
    } catch (e) {
      hit = e instanceof FormulaError ? e : new FormulaError('ERROR', String(e))
    }
    if (cache.size > CACHE_LIMIT) {
      cache.clear()
    }
    cache.set(body, hit)
  }
  if (hit instanceof FormulaError) {
    throw hit
  }
  return hit
}
