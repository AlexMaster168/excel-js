// Excel-операции над диапазонами: массовая запись, патчи стилей, рамки, очистка,
// автозаполнение (маркер заполнения), сортировка, «текущая область».
// Чистые функции: лист на входе, новый лист на выходе.

import {translateFormula} from '@core/formula/refShift'
import {compareValues, parseDateText, parseNumberText, rawToValue} from '@core/formula/values'
import type {BorderSide, CellBorder, CellRange, CellStyles, SheetState} from '@/redux/types'

export type CellPatch = Record<string, string | null>
export type StylePatch = Record<string, CellStyles | null>

function parseId(id: string): {row: number; col: number} {
  const i = id.indexOf(':')
  return {row: +id.slice(0, i), col: +id.slice(i + 1)}
}

/** Задаёт/удаляет значения (null — удалить) и, опционально, стили ячеек. */
export function setCells(sheet: SheetState, cells: CellPatch, styles?: StylePatch): SheetState {
  const dataState = {...sheet.dataState}
  let maxR = sheet.rowsCount - 1
  let maxC = sheet.colsCount - 1
  for (const [id, v] of Object.entries(cells)) {
    if (v === null || v === '') {
      delete dataState[id]
    } else {
      dataState[id] = v
      const {row, col} = parseId(id)
      if (row > maxR) maxR = row
      if (col > maxC) maxC = col
    }
  }
  let stylesState = sheet.stylesState
  if (styles) {
    stylesState = {...sheet.stylesState}
    for (const [id, st] of Object.entries(styles)) {
      if (st === null || Object.keys(st).length === 0) delete stylesState[id]
      else stylesState[id] = st
    }
  }
  return {...sheet, dataState, stylesState, rowsCount: maxR + 1, colsCount: maxC + 1}
}

/** Сливает патч стилей в ячейки; пустые значения в патче удаляют свойство. */
export function patchStyles(sheet: SheetState, ids: string[], patch: CellStyles): SheetState {
  const stylesState = {...sheet.stylesState}
  for (const id of ids) {
    const next: Record<string, unknown> = {...stylesState[id]}
    for (const [k, v] of Object.entries(patch)) {
      if (v === undefined || v === null || v === '') delete next[k]
      else next[k] = v
    }
    if (Object.keys(next).length) stylesState[id] = next as CellStyles
    else delete stylesState[id]
  }
  return {...sheet, stylesState}
}

export type BorderMode =
  | 'all' | 'outer' | 'inner' | 'none' | 'top' | 'bottom' | 'left' | 'right' | 'thickOuter'

/** Рамки диапазона по режиму (кнопка «Границы» в Excel). */
export function applyBorders(
    sheet: SheetState,
    range: CellRange,
    mode: BorderMode,
    color = '#000000'
): SheetState {
  const stylesState = {...sheet.stylesState}
  const thin: BorderSide = {style: 'thin', color}
  const thick: BorderSide = {style: 'medium', color}
  for (let r = range.r1; r <= range.r2; r++) {
    for (let c = range.c1; c <= range.c2; c++) {
      const id = `${r}:${c}`
      const st: CellStyles = {...stylesState[id]}
      const b: CellBorder = mode === 'none' ? {} : {...st.border}
      const top = r === range.r1
      const bottom = r === range.r2
      const left = c === range.c1
      const right = c === range.c2
      switch (mode) {
        case 'all':
          b.top = thin
          b.bottom = thin
          b.left = thin
          b.right = thin
          break
        case 'outer':
        case 'thickOuter': {
          const side = mode === 'outer' ? thin : thick
          if (top) b.top = side
          if (bottom) b.bottom = side
          if (left) b.left = side
          if (right) b.right = side
          break
        }
        case 'inner':
          if (!bottom) b.bottom = thin
          if (!right) b.right = thin
          break
        case 'top':
          if (top) b.top = thin
          break
        case 'bottom':
          if (bottom) b.bottom = thin
          break
        case 'left':
          if (left) b.left = thin
          break
        case 'right':
          if (right) b.right = thin
          break
        default:
          break
      }
      if (Object.keys(b).length) st.border = b
      else delete st.border
      if (Object.keys(st).length) stylesState[id] = st
      else delete stylesState[id]
    }
  }
  return {...sheet, stylesState}
}

export type ClearMode = 'contents' | 'formats' | 'all' | 'comments'

/** Очищает содержимое и/или форматы диапазона. */
export function clearRange(sheet: SheetState, range: CellRange, what: ClearMode): SheetState {
  const inRange = (id: string) => {
    const {row, col} = parseId(id)
    return row >= range.r1 && row <= range.r2 && col >= range.c1 && col <= range.c2
  }
  let {dataState, stylesState, comments} = sheet
  if (what === 'contents' || what === 'all') {
    dataState = {...dataState}
    for (const id of Object.keys(dataState)) if (inRange(id)) delete dataState[id]
  }
  if (what === 'formats' || what === 'all') {
    stylesState = {...stylesState}
    for (const id of Object.keys(stylesState)) if (inRange(id)) delete stylesState[id]
  }
  if ((what === 'comments' || what === 'all') && comments) {
    comments = {...comments}
    for (const id of Object.keys(comments)) if (inRange(id)) delete comments[id]
  }
  return {...sheet, dataState, stylesState, ...(comments ? {comments} : {})}
}

// ---------------- автозаполнение ----------------

/** Списки для рядов «Пн, Вт, …», «январь, февраль, …» — регистрирует i18n. */
const SERIES_LISTS: string[][] = []

export function registerSeriesList(list: string[]): void {
  const low = list.map(s => s.toLowerCase())
  if (low.length > 1 && !SERIES_LISTS.some(l => l.join('|') === low.join('|'))) {
    SERIES_LISTS.push(low)
  }
}

function matchCase(sample: string, word: string): string {
  if (sample.length > 1 && sample === sample.toUpperCase()) return word.toUpperCase()
  if (sample[0] && sample[0] === sample[0].toUpperCase()) return word[0].toUpperCase() + word.slice(1)
  return word
}

function formatLikeDate(sample: string, serial: number): string {
  const d = new Date(Date.UTC(1899, 11, 30) + Math.round(serial * 86400000))
  const p = (x: number) => String(x).padStart(2, '0')
  if (/^\d{4}-/.test(sample)) return `${d.getUTCFullYear()}-${p(d.getUTCMonth() + 1)}-${p(d.getUTCDate())}`
  if (/^\d{1,2}:\d{2}/.test(sample)) return `${p(d.getUTCHours())}:${p(d.getUTCMinutes())}`
  return `${p(d.getUTCDate())}.${p(d.getUTCMonth() + 1)}.${d.getUTCFullYear()}`
}

/** Значения ряда: прогрессия чисел, даты, списки дней/месяцев, «Текст 1» -> «Текст 2». */
export function seriesValues(source: string[], count: number): string[] {
  const n = source.length
  const out: string[] = []
  if (!n || count <= 0) return out
  const dates = source.map(s => (s.startsWith('=') ? null : parseDateText(s)))
  if (dates.every(d => d !== null) && source.every(s => /[.:-]/.test(s))) {
    const step = n > 1 ? (dates[n - 1]! - dates[0]!) / (n - 1) : 1
    for (let i = 1; i <= count; i++) out.push(formatLikeDate(source[n - 1], dates[n - 1]! + step * i))
    return out
  }
  const nums = source.map(s => (s.startsWith('=') ? null : parseNumberText(s)))
  if (nums.every(x => x !== null) && n > 1) {
    const step = (nums[n - 1]! - nums[0]!) / (n - 1)
    for (let i = 1; i <= count; i++) {
      out.push(String(Number((nums[n - 1]! + step * i).toPrecision(12))))
    }
    return out
  }
  const lower = source.map(s => s.toLowerCase())
  for (const list of SERIES_LISTS) {
    const idx = lower.map(s => list.indexOf(s))
    if (idx.every(i => i >= 0)) {
      const step = n > 1 ? idx[n - 1] - idx[n - 2] : 1
      for (let i = 1; i <= count; i++) {
        const k = (((idx[n - 1] + step * i) % list.length) + list.length) % list.length
        out.push(matchCase(source[n - 1], list[k]))
      }
      return out
    }
  }
  const m = /^(.*?)(\d+)(\D*)$/.exec(source[n - 1])
  if (m && m[1] !== '' && source.every(s => /\d+\D*$/.test(s) && !s.startsWith('='))) {
    const prev = n > 1 ? Number(/(\d+)\D*$/.exec(source[n - 2])![1]) : Number(m[2]) - 1
    const step = Number(m[2]) - prev
    for (let i = 1; i <= count; i++) {
      out.push(m[1] + String(Number(m[2]) + step * i).padStart(m[2].length, '0') + m[3])
    }
    return out
  }
  for (let i = 0; i < count; i++) out.push(source[i % n])
  return out
}

/**
 * Маркер заполнения: продолжает source до target (target содержит source и
 * расширяет его по одной оси в любую сторону).
 */
export function autofill(sheet: SheetState, source: CellRange, target: CellRange): SheetState {
  const cells: CellPatch = {}
  const styles: StylePatch = {}
  const vertical = target.r1 !== source.r1 || target.r2 !== source.r2
  const forward = vertical ? target.r2 > source.r2 : target.c2 > source.c2
  const [l1, l2] = vertical ? [source.c1, source.c2] : [source.r1, source.r2]
  const from = vertical ? source.r1 : source.c1
  const to = vertical ? source.r2 : source.c2
  const count = vertical
    ? (forward ? target.r2 - source.r2 : source.r1 - target.r1)
    : (forward ? target.c2 - source.c2 : source.c1 - target.c1)
  if (count <= 0) return sheet
  for (let line = l1; line <= l2; line++) {
    const id = (i: number) => (vertical ? `${i}:${line}` : `${line}:${i}`)
    const srcIdx: number[] = []
    for (let i = from; i <= to; i++) srcIdx.push(i)
    const ordered = forward ? srcIdx : [...srcIdx].reverse()
    const raws = ordered.map(i => sheet.dataState[id(i)] ?? '')
    const plain = raws.every(r => r !== '' && !r.startsWith('='))
    const values = plain ? seriesValues(raws, count) : []
    for (let k = 1; k <= count; k++) {
      const dst = forward ? to + k : from - k
      const srcPos = ordered[(k - 1) % ordered.length]
      const raw = sheet.dataState[id(srcPos)] ?? ''
      let value = raw
      if (raw.startsWith('=')) {
        const d = dst - srcPos
        value = translateFormula(raw, vertical ? d : 0, vertical ? 0 : d)
      } else if (values.length) {
        value = values[k - 1]
      }
      cells[id(dst)] = value === '' ? null : value
      styles[id(dst)] = sheet.stylesState[id(srcPos)] ?? null
    }
  }
  return setCells(sheet, cells, styles)
}

/** Сортирует строки диапазона по столбцу col; формулы сдвигаются вместе со строкой. */
export function sortRange(
    sheet: SheetState,
    range: CellRange,
    col: number,
    asc: boolean,
    header: boolean,
    order?: number[]
): SheetState {
  const start = header ? range.r1 + 1 : range.r1
  if (start >= range.r2) return sheet
  const rows: number[] = []
  for (let r = start; r <= range.r2; r++) rows.push(r)
  if (order && order.length === rows.length) return reorderRows(sheet, range, start, order)
  const keys = new Map(rows.map(r => {
    const raw = sheet.dataState[`${r}:${col}`]
    return [r, raw === undefined || raw === '' ? null : rawToValue(raw)] as const
  }))
  const sorted = [...rows].sort((a, b) => {
    const x = keys.get(a)!
    const y = keys.get(b)!
    // пустые всегда в конце, как в Excel
    if (x === null && y === null) return a - b
    if (x === null) return 1
    if (y === null) return -1
    let cmp = 0
    try {
      cmp = compareValues(x, y)
    } catch {
      cmp = 0
    }
    return (asc ? cmp : -cmp) || a - b
  })
  return reorderRows(sheet, range, start, sorted)
}

/** Переставляет строки диапазона: на место start+i встаёт строка order[i]. */
function reorderRows(sheet: SheetState, range: CellRange, start: number, order: number[]): SheetState {
  const cells: CellPatch = {}
  const styles: StylePatch = {}
  const comments = sheet.comments ? {...sheet.comments} : undefined
  const notes = comments
    ? order.map(src => {
        const line: Array<string | undefined> = []
        for (let c = range.c1; c <= range.c2; c++) line.push(comments[`${src}:${c}`])
        return line
      })
    : []
  order.forEach((srcRow, i) => {
    const dstRow = start + i
    for (let c = range.c1; c <= range.c2; c++) {
      const raw = sheet.dataState[`${srcRow}:${c}`]
      cells[`${dstRow}:${c}`] = raw === undefined ? null : translateFormula(raw, dstRow - srcRow, 0)
      styles[`${dstRow}:${c}`] = sheet.stylesState[`${srcRow}:${c}`] ?? null
    }
  })
  if (comments) {
    order.forEach((_, i) => {
      notes[i].forEach((text, j) => {
        const key = `${start + i}:${range.c1 + j}`
        if (text === undefined) delete comments[key]
        else comments[key] = text
      })
    })
  }
  const next = setCells(sheet, cells, styles)
  return comments ? {...next, comments} : next
}

/** Похоже ли, что у диапазона есть строка заголовков (для сортировки). */
export function guessHeader(sheet: SheetState, range: CellRange): boolean {
  if (range.r2 <= range.r1) return false
  let text = 0
  let filled = 0
  for (let c = range.c1; c <= range.c2; c++) {
    const raw = sheet.dataState[`${range.r1}:${c}`]
    if (!raw) continue
    filled++
    if (typeof rawToValue(raw) === 'string') text++
  }
  if (!filled || text < filled) return false
  // заголовок — если ниже есть хоть одно число, или шапка выделена жирным
  for (let c = range.c1; c <= range.c2; c++) {
    if (sheet.stylesState[`${range.r1}:${c}`]?.fontWeight === 'bold') return true
    const below = sheet.dataState[`${range.r1 + 1}:${c}`]
    if (below && typeof rawToValue(below) !== 'string') return true
  }
  return false
}

/** «Текущая область» Excel: сплошной блок данных вокруг ячейки. */
export function currentRegion(sheet: SheetState, row: number, col: number): CellRange {
  const has = (r: number, c: number) => r >= 0 && c >= 0 && !!sheet.dataState[`${r}:${c}`]
  const reg = {r1: row, c1: col, r2: row, c2: col}
  let changed = true
  let guard = 0
  while (changed && guard++ < 10000) {
    changed = false
    const rowHas = (r: number) => {
      for (let c = reg.c1 - 1; c <= reg.c2 + 1; c++) if (has(r, c)) return true
      return false
    }
    const colHas = (c: number) => {
      for (let r = reg.r1 - 1; r <= reg.r2 + 1; r++) if (has(r, c)) return true
      return false
    }
    if (reg.r1 > 0 && rowHas(reg.r1 - 1)) { reg.r1--; changed = true }
    if (rowHas(reg.r2 + 1)) { reg.r2++; changed = true }
    if (reg.c1 > 0 && colHas(reg.c1 - 1)) { reg.c1--; changed = true }
    if (colHas(reg.c2 + 1)) { reg.c2++; changed = true }
  }
  return reg
}
