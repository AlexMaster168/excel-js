// Перепись ссылок в формулах (как в Excel):
//  - вставка/удаление строк и столбцов: A5 -> A6, ссылка на удалённую ячейку -> #REF!,
//    диапазоны сжимаются/растягиваются; ссылки с других листов (Лист1!A5) тоже;
//  - копирование со смещением: относительные ссылки едут, $абсолютные стоят;
//  - переименование и удаление листа.
// Всё построено на одном сканере ссылок, который пропускает строки "..." и
// понимает префиксы листов (Лист1!, 'Мой лист'!), диапазоны A1:B2, A:C, 1:3.

import {colToLetters, lettersToCol} from '@core/formula/cellRef'

type Axis = 'row' | 'col'
type Kind = 'insert' | 'delete'

interface CellPart {
  colAbs: boolean
  col: number
  rowAbs: boolean
  row: number
}

interface LinePart {
  abs: boolean
  i: number
}

/** Ссылка, найденная сканером. */
export type RefToken =
  | {type: 'cell'; sheet?: string; prefix: string; a: CellPart}
  | {type: 'range'; sheet?: string; prefix: string; a: CellPart; b: CellPart}
  | {type: 'cols'; sheet?: string; prefix: string; a: LinePart; b: LinePart}
  | {type: 'rows'; sheet?: string; prefix: string; a: LinePart; b: LinePart}

type BareRef = RefToken extends infer T ? (T extends RefToken ? Omit<T, 'sheet' | 'prefix'> : never) : never

const ID_CHAR = /[\wА-Яа-яЁёІіЇїЄєҐґ.$]/
const NAME_START = /[A-Za-zА-Яа-яЁёІіЇїЄєҐґ_]/
const CELL_RE = /^(\$?)([A-Za-z]{1,3})(\$?)(\d+)/
const COLS_RE = /^(\$?)([A-Za-z]{1,3}):(\$?)([A-Za-z]{1,3})(?![A-Za-z0-9_(!.])/
const ROWS_RE = /^(\$?)(\d+):(\$?)(\d+)(?![0-9.!])/
const AFTER_REF = /[A-Za-z0-9_(!.]/

function cellPart(m: RegExpExecArray): CellPart {
  return {colAbs: !!m[1], col: lettersToCol(m[2]), rowAbs: !!m[3], row: +m[4] - 1}
}

function printCell(p: CellPart): string {
  return `${p.colAbs ? '$' : ''}${colToLetters(p.col)}${p.rowAbs ? '$' : ''}${p.row + 1}`
}

function printLine(p: LinePart, axis: 'cols' | 'rows'): string {
  return (p.abs ? '$' : '') + (axis === 'cols' ? colToLetters(p.i) : String(p.i + 1))
}

/** Текст ссылки без префикса листа. */
export function printRef(t: RefToken): string {
  switch (t.type) {
    case 'cell': return printCell(t.a)
    case 'range': return `${printCell(t.a)}:${printCell(t.b)}`
    case 'cols': return `${printLine(t.a, 'cols')}:${printLine(t.b, 'cols')}`
    case 'rows': return `${printLine(t.a, 'rows')}:${printLine(t.b, 'rows')}`
  }
}

/** Пытается прочитать ссылку (без префикса) в позиции i. */
function readRef(s: string, i: number): {len: number; tok: BareRef} | null {
  const rest = s.slice(i)
  let m = COLS_RE.exec(rest)
  if (m) {
    return {
      len: m[0].length,
      tok: {type: 'cols', a: {abs: !!m[1], i: lettersToCol(m[2])}, b: {abs: !!m[3], i: lettersToCol(m[4])}}
    }
  }
  m = ROWS_RE.exec(rest)
  if (m && +m[2] > 0 && +m[4] > 0) {
    return {
      len: m[0].length,
      tok: {type: 'rows', a: {abs: !!m[1], i: +m[2] - 1}, b: {abs: !!m[3], i: +m[4] - 1}}
    }
  }
  m = CELL_RE.exec(rest)
  if (m && +m[4] > 0) {
    let len = m[0].length
    const a = cellPart(m)
    if (rest[len] === ':') {
      const m2 = CELL_RE.exec(rest.slice(len + 1))
      if (m2 && +m2[4] > 0 && !AFTER_REF.test(rest[len + 1 + m2[0].length] || '')) {
        len += 1 + m2[0].length
        return {len, tok: {type: 'range', a, b: cellPart(m2)}}
      }
    }
    if (AFTER_REF.test(rest[len] || '')) return null
    return {len, tok: {type: 'cell', a}}
  }
  return null
}

/**
 * Обходит ссылки формулы и заменяет их результатом fn (null — оставить как есть).
 * Не-формулы (без '=') возвращаются без изменений.
 */
export function rewriteRefs(raw: string, fn: (t: RefToken) => string | null): string {
  if (!raw.startsWith('=')) return raw
  let out = '='
  let i = 1
  const s = raw
  while (i < s.length) {
    const ch = s[i]
    if (ch === '"') {
      let j = i + 1
      while (j < s.length) {
        if (s[j] === '"' && s[j + 1] === '"') j += 2
        else if (s[j] === '"') break
        else j++
      }
      out += s.slice(i, j + 1)
      i = j + 1
      continue
    }
    const prev = i > 1 ? s[i - 1] : ''
    const boundary = !prev || !ID_CHAR.test(prev)
    // префикс листа
    let prefix = ''
    let sheet: string | undefined
    let j = i
    if (ch === "'" && boundary) {
      let k = i + 1
      let name = ''
      while (k < s.length) {
        if (s[k] === "'" && s[k + 1] === "'") {
          name += "'"
          k += 2
        } else if (s[k] === "'") {
          break
        } else {
          name += s[k++]
        }
      }
      if (s[k + 1] === '!') {
        prefix = s.slice(i, k + 2)
        sheet = name
        j = k + 2
      }
    } else if (boundary && NAME_START.test(ch)) {
      const m = /^[A-Za-zА-Яа-яЁёІіЇїЄєҐґ_][\wА-Яа-яЁёІіЇїЄєҐґ.]*!/.exec(s.slice(i))
      if (m) {
        prefix = m[0]
        sheet = m[0].slice(0, -1)
        j = i + m[0].length
      }
    }
    if (prefix || (boundary && (ch === '$' || NAME_START.test(ch) || /\d/.test(ch)))) {
      const hit = readRef(s, j)
      if (hit) {
        const tok = {...hit.tok, sheet, prefix} as RefToken
        const rep = fn(tok)
        out += rep === null ? s.slice(i, j + hit.len) : rep
        i = j + hit.len
        continue
      }
      if (prefix) {
        out += prefix
        i = j
        continue
      }
    }
    // имя/число целиком — чтобы не искать ссылки внутри LOG10 или 1E5
    if (boundary && (NAME_START.test(ch) || /\d/.test(ch))) {
      const m = /^[\wА-Яа-яЁёІіЇїЄєҐґ.]+/.exec(s.slice(i))!
      out += m[0]
      i += m[0].length
      continue
    }
    out += ch
    i++
  }
  return out
}

/** Новый индекс линии или null (линия удалена). */
function shiftIndex(i: number, kind: Kind, index: number, count: number): number | null {
  if (kind === 'insert') return i >= index ? i + count : i
  if (i >= index && i < index + count) return null
  return i >= index + count ? i - count : i
}

/** Новые границы отрезка или null (схлопнулся). */
function shiftSpan(lo: number, hi: number, kind: Kind, index: number, count: number): [number, number] | null {
  if (kind === 'insert') {
    if (index <= lo) return [lo + count, hi + count]
    return index <= hi ? [lo, hi + count] : [lo, hi]
  }
  const end = index + count - 1
  const keepLo = lo < index ? lo : lo > end ? lo - count : index
  const keepHi = hi > end ? hi - count : hi < index ? hi : index - 1
  return keepHi < keepLo ? null : [keepLo, keepHi]
}

export interface ShiftScope {
  /** Формула лежит на изменяемом листе (её ссылки без префикса тоже едут). */
  own: boolean
  /** Имя изменяемого листа (ссылки с этим префиксом едут). */
  sheet?: string
}

function affected(t: RefToken, scope: ShiftScope): boolean {
  if (t.sheet === undefined) return scope.own
  return !!scope.sheet && t.sheet.toLowerCase() === scope.sheet.toLowerCase()
}

/**
 * Переписывает ссылки сырого значения ячейки при вставке/удалении `count` линий
 * начиная с `index`. Не-формулы возвращает как есть. Строковые литералы не трогает.
 */
export function shiftFormula(
    raw: string, axis: Axis, kind: Kind, index: number,
    scope: ShiftScope = {own: true}, count = 1
): string {
  if (!raw.startsWith('=')) return raw
  return rewriteRefs(raw, t => {
    if (!affected(t, scope)) return null
    const dead = t.prefix + '#REF!'
    switch (t.type) {
      case 'cell': {
        const key = axis === 'row' ? 'row' : 'col'
        const moved = shiftIndex(t.a[key], kind, index, count)
        if (moved === null) return dead
        return t.prefix + printCell({...t.a, [key]: moved})
      }
      case 'range': {
        const key = axis === 'row' ? 'row' : 'col'
        const swap = t.a[key] > t.b[key]
        const [lo, hi] = swap ? [t.b, t.a] : [t.a, t.b]
        const span = shiftSpan(lo[key], hi[key], kind, index, count)
        if (!span) return dead
        const nLo = {...lo, [key]: span[0]}
        const nHi = {...hi, [key]: span[1]}
        return t.prefix + (swap ? `${printCell(nHi)}:${printCell(nLo)}` : `${printCell(nLo)}:${printCell(nHi)}`)
      }
      case 'cols':
      case 'rows': {
        if ((t.type === 'cols') !== (axis === 'col')) return null
        const lo = Math.min(t.a.i, t.b.i)
        const hi = Math.max(t.a.i, t.b.i)
        const span = shiftSpan(lo, hi, kind, index, count)
        if (!span) return dead
        const a = {abs: t.a.abs, i: span[0]}
        const b = {abs: t.b.abs, i: span[1]}
        return t.prefix + `${printLine(a, t.type)}:${printLine(b, t.type)}`
      }
    }
  })
}

function moveCell(p: CellPart, dRow: number, dCol: number): CellPart | null {
  const row = p.rowAbs ? p.row : p.row + dRow
  const col = p.colAbs ? p.col : p.col + dCol
  return row < 0 || col < 0 ? null : {...p, row, col}
}

/**
 * Копирование формулы со смещением (copy/paste, автозаполнение): относительные
 * ссылки едут (в том числе на другие листы), абсолютные ($A$1) остаются, как в Excel.
 */
export function translateFormula(raw: string, dRow: number, dCol: number): string {
  if (!raw.startsWith('=') || (dRow === 0 && dCol === 0)) return raw
  return rewriteRefs(raw, t => {
    const dead = t.prefix + '#REF!'
    switch (t.type) {
      case 'cell': {
        const a = moveCell(t.a, dRow, dCol)
        return a ? t.prefix + printCell(a) : dead
      }
      case 'range': {
        const a = moveCell(t.a, dRow, dCol)
        const b = moveCell(t.b, dRow, dCol)
        return a && b ? `${t.prefix}${printCell(a)}:${printCell(b)}` : dead
      }
      case 'cols':
      case 'rows': {
        const d = t.type === 'cols' ? dCol : dRow
        const a = t.a.abs ? t.a.i : t.a.i + d
        const b = t.b.abs ? t.b.i : t.b.i + d
        if (a < 0 || b < 0) return dead
        return t.prefix + `${printLine({abs: t.a.abs, i: a}, t.type)}:${printLine({abs: t.b.abs, i: b}, t.type)}`
      }
    }
  })
}

const PLAIN_SHEET = /^[A-Za-zА-Яа-яЁёІіЇїЄєҐґ_][\wА-Яа-яЁёІіЇїЄєҐґ.]*$/

/** Имя листа для формулы: в кавычках, если в нём пробелы/спецсимволы или оно похоже на ссылку. */
export function quoteSheetName(name: string): string {
  if (PLAIN_SHEET.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) && !/^(R\d*C\d*|TRUE|FALSE)$/i.test(name)) {
    return name
  }
  return `'${name.replace(/'/g, "''")}'`
}

/** Переименование листа: Старое!A1 -> Новое!A1 во всех ссылках. */
export function renameSheetInFormula(raw: string, from: string, to: string): string {
  if (!raw.startsWith('=')) return raw
  const low = from.toLowerCase()
  return rewriteRefs(raw, t =>
    t.sheet !== undefined && t.sheet.toLowerCase() === low
      ? quoteSheetName(to) + '!' + printRef(t)
      : null)
}

/** Удаление листа: ссылки на него становятся #REF!. */
export function dropSheetInFormula(raw: string, name: string): string {
  if (!raw.startsWith('=')) return raw
  const low = name.toLowerCase()
  return rewriteRefs(raw, t =>
    t.sheet !== undefined && t.sheet.toLowerCase() === low ? '#REF!' : null)
}
