// Автофильтр: уникальные показанные значения столбца и расчёт скрытых строк.

import type {SheetDisplay} from '@core/format/display'
import {FormulaError, rawToValue} from '@core/formula/values'
import type {CellValue} from '@core/formula/values'
import type {CellRange, ColumnFilter, FilterCondition} from '@/redux/types'

/** Маска с * и ? -> регулярное выражение (без учёта регистра). */
function maskRegex(mask: string): RegExp {
  const src = mask.replace(/[.+^${}()|[\]\\]/g, '\\$&').replace(/\*/g, '.*').replace(/\?/g, '.')
  return new RegExp('^' + src + '$', 'i')
}

/** Подходит ли ячейка (показанный текст + значение) под одно условие. */
export function matchCondition(cond: FilterCondition, text: string, value: CellValue): boolean {
  const needle = cond.value.trim().toLowerCase()
  const hay = text.toLowerCase()
  switch (cond.op) {
    case 'beginsWith': return hay.startsWith(needle)
    case 'notBeginsWith': return !hay.startsWith(needle)
    case 'endsWith': return hay.endsWith(needle)
    case 'notEndsWith': return !hay.endsWith(needle)
    case 'contains': return hay.includes(needle)
    case 'notContains': return !hay.includes(needle)
  }
  const target = rawToValue(cond.value.trim())
  const numeric = typeof target === 'number' && typeof value === 'number'
  if (cond.op === 'equal' || cond.op === 'notEqual') {
    let eq: boolean
    if (needle === '') eq = text === ''
    else if (numeric) eq = Math.abs((value as number) - (target as number)) < 1e-9
    else eq = /[*?]/.test(needle) ? maskRegex(needle).test(text) : hay === needle
    return cond.op === 'equal' ? eq : !eq
  }
  // больше/меньше: числа (и даты) — по значению, текст — по алфавиту, пустые не проходят
  if (text === '' || value instanceof FormulaError) return false
  let cmp: number
  if (numeric) cmp = (value as number) - (target as number)
  else if (typeof target === 'number' || typeof value === 'number') return false
  else cmp = hay.localeCompare(needle)
  switch (cond.op) {
    case 'greaterThan': return cmp > 0
    case 'greaterThanOrEqual': return cmp >= 0
    case 'lessThan': return cmp < 0
    case 'lessThanOrEqual': return cmp <= 0
  }
  return false
}

/** Проходит ли ячейка отбор столбца. */
export function passesFilter(f: ColumnFilter, text: string, value: CellValue): boolean {
  if (f.custom && f.custom.items.length) {
    const res = f.custom.items.map(c => matchCondition(c, text, value))
    return f.custom.and ? res.every(Boolean) : res.some(Boolean)
  }
  return f.values ? f.values.includes(text) : true
}

// ---------------- customFilters в OOXML ----------------

const FILE_OPS: Partial<Record<FilterCondition['op'], string>> = {
  notEqual: 'notEqual', greaterThan: 'greaterThan', greaterThanOrEqual: 'greaterThanOrEqual',
  lessThan: 'lessThan', lessThanOrEqual: 'lessThanOrEqual'
}

const escXml = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')

/** Условие -> <customFilter>: текстовые операторы пишутся масками, как это делает Excel. */
function conditionXml(c: FilterCondition): string {
  const v = c.value.trim()
  const raw = rawToValue(v)
  // числа и даты — числом (дата — серийным номером)
  const val = typeof raw === 'number' ? String(raw) : v
  const masks: Partial<Record<FilterCondition['op'], [string, boolean]>> = {
    beginsWith: [val + '*', false], notBeginsWith: [val + '*', true],
    endsWith: ['*' + val, false], notEndsWith: ['*' + val, true],
    contains: ['*' + val + '*', false], notContains: ['*' + val + '*', true]
  }
  const mask = masks[c.op]
  if (mask) return `<customFilter${mask[1] ? ' operator="notEqual"' : ''} val="${escXml(mask[0])}"/>`
  const op = FILE_OPS[c.op]
  return `<customFilter${op ? ` operator="${op}"` : ''} val="${escXml(val)}"/>`
}

/** Пользовательский отбор -> <customFilters>. */
export function customFiltersXml(custom: NonNullable<ColumnFilter['custom']>): string {
  return `<customFilters${custom.and ? ' and="1"' : ''}>${custom.items.map(conditionXml).join('')}</customFilters>`
}

const unxml = (s: string) => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'").replace(/&amp;/g, '&')

/** <customFilters> из файла -> условия (маски *x*, x*, *x — обратно в текстовые операторы). */
export function parseCustomFilters(xml: string): ColumnFilter['custom'] | null {
  const m = /<customFilters\b([^>]*)>([\s\S]*?)<\/customFilters>/.exec(xml)
  if (!m) return null
  const items: FilterCondition[] = []
  for (const cf of m[2].matchAll(/<customFilter\b([^>]*?)\/?>/g)) {
    const op = /operator="([^"]+)"/.exec(cf[1])?.[1] || 'equal'
    const val = unxml(/val="([^"]*)"/.exec(cf[1])?.[1] ?? '')
    const not = op === 'notEqual'
    if (op === 'equal' || not) {
      const inner = /^\*(.+)\*$/.exec(val)
      const begins = /^([^*]+)\*$/.exec(val)
      const ends = /^\*([^*]+)$/.exec(val)
      if (inner && !/[*?]/.test(inner[1])) items.push({op: not ? 'notContains' : 'contains', value: inner[1]})
      else if (begins && !/\?/.test(begins[1])) items.push({op: not ? 'notBeginsWith' : 'beginsWith', value: begins[1]})
      else if (ends && !/\?/.test(ends[1])) items.push({op: not ? 'notEndsWith' : 'endsWith', value: ends[1]})
      else items.push({op: not ? 'notEqual' : 'equal', value: val})
      continue
    }
    if (['greaterThan', 'greaterThanOrEqual', 'lessThan', 'lessThanOrEqual'].includes(op)) {
      items.push({op: op as FilterCondition['op'], value: val})
    }
  }
  if (!items.length) return null
  return {and: /and="(1|true)"/.test(m[1]), items}
}

/** Отбор задан (не пустой)? */
export function isFilterActive(f: ColumnFilter | undefined): boolean {
  return !!f && (!!f.custom?.items.length || !!f.values)
}

export interface FilterValue {
  text: string
  count: number
  /** Ключ сортировки списка: числа по значению, текст по алфавиту. */
  num: number | null
}

/** Уникальные значения столбца col в строках данных фильтра (без шапки). */
export function columnValues(display: SheetDisplay, sheetIndex: number, range: CellRange, col: number): FilterValue[] {
  const map = new Map<string, FilterValue>()
  for (let r = range.r1 + 1; r <= range.r2; r++) {
    const d = display.cell(sheetIndex, r, col)
    const text = d.text
    const hit = map.get(text)
    if (hit) hit.count++
    else map.set(text, {text, count: 1, num: typeof d.value === 'number' ? d.value : null})
  }
  return [...map.values()].sort((a, b) => {
    if (a.text === '') return 1
    if (b.text === '') return -1
    if (a.num !== null && b.num !== null) return a.num - b.num
    if (a.num !== null) return -1
    if (b.num !== null) return 1
    return a.text.localeCompare(b.text)
  })
}

/** Строки данных, не прошедшие хотя бы один отбор по столбцу. */
export function hiddenByFilter(
    display: SheetDisplay, sheetIndex: number, range: CellRange,
    columns: Record<string, ColumnFilter>
): number[] {
  const active = Object.entries(columns)
      .filter(([c, f]) => +c >= range.c1 && +c <= range.c2 && isFilterActive(f))
      .map(([c, f]) => {
        const set = f.custom?.items.length ? null : new Set(f.values)
        return [+c, f, set] as const
      })
  if (!active.length) return []
  const hidden: number[] = []
  for (let r = range.r1 + 1; r <= range.r2; r++) {
    for (const [c, f, set] of active) {
      const d = display.cell(sheetIndex, r, c)
      if (set ? !set.has(d.text) : !passesFilter(f, d.text, d.value)) {
        hidden.push(r)
        break
      }
    }
  }
  return hidden
}
