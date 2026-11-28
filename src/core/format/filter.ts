// Автофильтр: уникальные показанные значения столбца и расчёт скрытых строк.

import type {SheetDisplay} from '@core/format/display'
import {FormulaError, rawToValue, serialToParts} from '@core/formula/values'
import {formatKind} from '@core/format/numfmt'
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

/** Контекст столбца для отборов, которым нужна статистика или оформление. */
export interface FilterContext {
  /** Числа столбца по возрастанию (для «первых 10» и среднего). */
  sorted?: number[]
  mean?: number
  /** Цвета ячейки: заливка и шрифт (#RRGGBB, 'none' — без заливки). */
  style?: {fill: string; font: string}
}

const normColor = (c: string | undefined) => (c ? c.trim().toUpperCase() : 'NONE')

/** Подходит ли значение под группу дат {год, месяц?, день?}. */
export function inDateGroups(groups: NonNullable<ColumnFilter['dates']>, value: CellValue): boolean {
  if (typeof value !== 'number' || !isFinite(value)) return false
  const p = serialToParts(value)
  return groups.some(g => g.y === p.y && (g.m === undefined || g.m === p.m) && (g.d === undefined || g.d === p.d))
}

/** Проходит ли ячейка отбор столбца. */
export function passesFilter(f: ColumnFilter, text: string, value: CellValue, ctx: FilterContext = {}): boolean {
  if (f.color) {
    const st = ctx.style || {fill: 'none', font: '#000000'}
    return normColor(f.color.kind === 'fill' ? st.fill : st.font) === normColor(f.color.color)
  }
  if (f.top10) {
    const s = ctx.sorted || []
    if (typeof value !== 'number' || !s.length) return false
    const n = Math.min(s.length, Math.max(1, f.top10.percent ? Math.floor(s.length * f.top10.count / 100) : Math.floor(f.top10.count)))
    return f.top10.top ? value >= s[s.length - n] : value <= s[n - 1]
  }
  if (f.dynamic) {
    if (typeof value !== 'number' || ctx.mean === undefined) return false
    return f.dynamic === 'aboveAverage' ? value > ctx.mean : value < ctx.mean
  }
  if (f.custom && f.custom.items.length) {
    const res = f.custom.items.map(c => matchCondition(c, text, value))
    return f.custom.and ? res.every(Boolean) : res.some(Boolean)
  }
  if (f.values || f.dates) {
    return (!!f.values && f.values.includes(text)) || (!!f.dates && inDateGroups(f.dates, value))
  }
  return true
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

/**
 * Отбор столбца -> <filterColumn>. colorDxf — номер dxf-стиля с цветом для colorFilter
 * (заводится в styles.xml при экспорте).
 */
export function filterColumnXml(colId: number, f: ColumnFilter, colorDxf?: number): string {
  let inner = ''
  if (f.color && colorDxf !== undefined) {
    inner = `<colorFilter dxfId="${colorDxf}"${f.color.kind === 'font' ? ' cellColor="0"' : ''}/>`
  } else if (f.top10) {
    inner = `<top10${f.top10.top ? '' : ' top="0"'}${f.top10.percent ? ' percent="1"' : ''} val="${f.top10.count}"/>`
  } else if (f.dynamic) {
    inner = `<dynamicFilter type="${f.dynamic}"/>`
  } else if (f.custom?.items.length) {
    inner = customFiltersXml(f.custom)
  } else if (f.values || f.dates) {
    const values = f.values || []
    const dates = (f.dates || []).map(g => {
      const grouping = g.d !== undefined ? 'day' : g.m !== undefined ? 'month' : 'year'
      return `<dateGroupItem year="${g.y}"${g.m !== undefined ? ` month="${g.m}"` : ''}${g.d !== undefined ? ` day="${g.d}"` : ''} dateTimeGrouping="${grouping}"/>`
    }).join('')
    inner = `<filters${values.includes('') ? ' blank="1"' : ''}>` +
      values.filter(v => v !== '').map(v => `<filter val="${escXml(v)}"/>`).join('') + dates + '</filters>'
  }
  return inner ? `<filterColumn colId="${colId}">${inner}</filterColumn>` : ''
}

/**
 * <filterColumn> из файла -> отбор. dxfColor(id) — цвет заливки/шрифта dxf-стиля
 * из styles.xml (для фильтра по цвету).
 */
export function parseFilterColumn(xml: string, dxfColor: (id: number, kind: 'fill' | 'font') => string | undefined = () => undefined): ColumnFilter | null {
  const custom = parseCustomFilters(xml)
  if (custom) return {custom}
  const top = /<top10\b([^>]*)\/?>/.exec(xml)
  if (top) {
    const attr = (n: string) => new RegExp(`\\b${n}="([^"]*)"`).exec(top[1])?.[1]
    return {top10: {top: !/^(0|false)$/.test(attr('top') || '1'), percent: /^(1|true)$/.test(attr('percent') || '0'), count: Number(attr('val') || 10)}}
  }
  const dyn = /<dynamicFilter\b[^>]*type="(aboveAverage|belowAverage)"/.exec(xml)
  if (dyn) return {dynamic: dyn[1] as 'aboveAverage' | 'belowAverage'}
  const col = /<colorFilter\b([^>]*)\/?>/.exec(xml)
  if (col) {
    const id = Number(/dxfId="(\d+)"/.exec(col[1])?.[1])
    const kind = /cellColor="(0|false)"/.test(col[1]) ? 'font' : 'fill'
    const color = Number.isFinite(id) ? dxfColor(id, kind) : undefined
    return color ? {color: {kind, color}} : null
  }
  const fl = /<filters\b([^>]*)>([\s\S]*?)<\/filters>|<filters\b([^>]*)\/>/.exec(xml)
  if (!fl) return null
  const values = [...(fl[2] || '').matchAll(/<filter val="([^"]*)"/g)].map(x => unxml(x[1]))
  if (/blank="(1|true)"/.test(fl[1] || fl[3] || '')) values.push('')
  const dates = [...(fl[2] || '').matchAll(/<dateGroupItem\b([^>]*)\/?>/g)].map(m => {
    const n = (k: string) => {
      const v = new RegExp(`\\b${k}="(\\d+)"`).exec(m[1])?.[1]
      return v === undefined ? undefined : Number(v)
    }
    const grouping = /dateTimeGrouping="(\w+)"/.exec(m[1])?.[1] || 'day'
    const g: {y: number; m?: number; d?: number} = {y: n('year') || 1900}
    if (grouping !== 'year' && n('month') !== undefined) g.m = n('month')
    if (!['year', 'month'].includes(grouping) && n('day') !== undefined) g.d = n('day')
    return g
  })
  const out: ColumnFilter = {}
  if (values.length || !dates.length) out.values = values
  if (dates.length) out.dates = dates
  return out
}

/** Отбор задан (не пустой)? */
export function isFilterActive(f: ColumnFilter | undefined): boolean {
  return !!f && (!!f.custom?.items.length || !!f.values || !!f.dates || !!f.top10 || !!f.dynamic || !!f.color)
}

export interface FilterValue {
  text: string
  count: number
  /** Ключ сортировки списка: числа по значению, текст по алфавиту. */
  num: number | null
  /** Части даты, если ячейка с форматом даты (для дерева дат). */
  date?: {y: number; m: number; d: number}
}

const DATE_KINDS = new Set(['date', 'datetime', 'longdate'])

/** Уникальные значения столбца col в строках данных фильтра (без шапки). */
export function columnValues(display: SheetDisplay, sheetIndex: number, range: CellRange, col: number): FilterValue[] {
  const map = new Map<string, FilterValue>()
  for (let r = range.r1 + 1; r <= range.r2; r++) {
    const d = display.cell(sheetIndex, r, col)
    const text = d.text
    const hit = map.get(text)
    if (hit) {
      hit.count++
      continue
    }
    const fv: FilterValue = {text, count: 1, num: typeof d.value === 'number' ? d.value : null}
    if (typeof d.value === 'number' && isFinite(d.value) && DATE_KINDS.has(formatKind(display.formatAt(sheetIndex, r, col)))) {
      const p = serialToParts(d.value)
      fv.date = {y: p.y, m: p.m, d: p.d}
    }
    map.set(text, fv)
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
    columns: Record<string, ColumnFilter>,
    styleOf?: (r: number, c: number) => {fill: string; font: string}
): number[] {
  const active = Object.entries(columns)
      .filter(([c, f]) => +c >= range.c1 && +c <= range.c2 && isFilterActive(f))
      .map(([c, f]) => {
        // простой список значений — быстрым путём через Set
        const plain = f.values && !f.dates && !f.custom?.items.length && !f.top10 && !f.dynamic && !f.color
        const ctx: FilterContext = {}
        if (f.top10 || f.dynamic) {
          const nums: number[] = []
          for (let r = range.r1 + 1; r <= range.r2; r++) {
            const v = display.cell(sheetIndex, r, +c).value
            if (typeof v === 'number' && isFinite(v)) nums.push(v)
          }
          ctx.sorted = nums.sort((a, b) => a - b)
          ctx.mean = nums.length ? nums.reduce((a, b) => a + b, 0) / nums.length : undefined
        }
        return [+c, f, plain ? new Set(f.values) : null, ctx] as const
      })
  if (!active.length) return []
  const hidden: number[] = []
  for (let r = range.r1 + 1; r <= range.r2; r++) {
    for (const [c, f, set, ctx] of active) {
      const d = display.cell(sheetIndex, r, c)
      const cx = f.color && styleOf ? {...ctx, style: styleOf(r, c)} : ctx
      if (set ? !set.has(d.text) : !passesFilter(f, d.text, d.value, cx)) {
        hidden.push(r)
        break
      }
    }
  }
  return hidden
}
