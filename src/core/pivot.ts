// Сводная таблица: группировка строк источника по полям строк/столбцов и агрегаты
// значений. Раскладка табличная, как в Excel: поля строк — отдельные столбцы,
// промежуточные итоги по внешнему полю, общий итог по строкам и столбцам.

import type {CellRange, CellStyles, PivotAgg, PivotTable} from '@/redux/types'

export interface PivotCell {
  v: string | number | null
  kind: 'corner' | 'header' | 'label' | 'value' | 'subtotal' | 'grand'
  /** Номер значения (для формата): индекс в def.values. */
  vi?: number
}

export interface PivotReader {
  (r: number, c: number): {text: string; value: unknown}
}

export interface PivotLabels {
  total: string
  grand: string
  /** Подпись значения: «Сумма по Цена». */
  caption: (agg: PivotAgg, field: string) => string
  blank: string
  /** Подпись над несколькими значениями (как «Values» в Excel). */
  values?: string
}

type Acc = {sum: number; count: number; nums: number; min: number; max: number}

const newAcc = (): Acc => ({sum: 0, count: 0, nums: 0, min: Infinity, max: -Infinity})

function add(acc: Acc, v: unknown): void {
  if (v === null || v === '' || v === undefined) return
  acc.count++
  if (typeof v === 'number' && isFinite(v)) {
    acc.nums++
    acc.sum += v
    if (v < acc.min) acc.min = v
    if (v > acc.max) acc.max = v
  }
}

function result(acc: Acc | undefined, agg: PivotAgg): number | null {
  if (!acc) return null
  switch (agg) {
    case 'count': return acc.count || null
    case 'average': return acc.nums ? acc.sum / acc.nums : null
    case 'min': return acc.nums ? acc.min : null
    case 'max': return acc.nums ? acc.max : null
    default: return acc.nums ? acc.sum : null
  }
}

/** Ключ сортировки подписи: числа по значению, текст по алфавиту, пустые в конце. */
function sortKeys(items: Map<string, unknown>): string[] {
  return [...items.keys()].sort((a, b) => {
    const va = items.get(a)
    const vb = items.get(b)
    if (a === '') return 1
    if (b === '') return -1
    if (typeof va === 'number' && typeof vb === 'number') return va - vb
    if (typeof va === 'number') return -1
    if (typeof vb === 'number') return 1
    return a.localeCompare(b)
  })
}

/** Заголовки полей источника (первая строка диапазона). */
export function pivotFields(range: CellRange, read: PivotReader): string[] {
  const out: string[] = []
  for (let c = range.c1; c <= range.c2; c++) {
    const text = read(range.r1, c).text.trim()
    out.push(text || `#${c - range.c1 + 1}`)
  }
  return out
}

/** Строит сетку сводной таблицы. */
export function buildPivot(def: Pick<PivotTable, 'source' | 'rows' | 'cols' | 'values' | 'filters'>, read: PivotReader, labels: PivotLabels): PivotCell[][] {
  const g = def.source.range
  const fields = pivotFields(g, read)
  const rowF = def.rows.filter(f => f < fields.length)
  const colF = def.cols.filter(f => f < fields.length).slice(0, 1)
  const vals = def.values.filter(v => v.field < fields.length)
  const label = (r: number, f: number) => {
    const d = read(r, g.c1 + f)
    return {text: d.text === '' ? labels.blank : d.text, value: d.value}
  }
  // отбор: значения поля, которые оставляем
  const filters = (def.filters || []).filter(f => f.field < fields.length)
  // уникальные подписи полей с их значениями (для сортировки)
  const rowKeys = new Map<string, unknown[]>()
  const colItems = new Map<string, unknown>()
  const cells = new Map<string, Acc[]>()
  const accOf = (key: string) => {
    let a = cells.get(key)
    if (!a) {
      a = vals.map(newAcc)
      cells.set(key, a)
    }
    return a
  }
  const SEP = '\u0001'
  for (let r = g.r1 + 1; r <= g.r2; r++) {
    // полностью пустые строки источника пропускаем
    let empty = true
    for (let c = g.c1; c <= g.c2 && empty; c++) if (read(r, c).text !== '') empty = false
    if (empty) continue
    if (filters.some(f => !f.values.includes(label(r, f.field).text))) continue
    const parts = rowF.map(f => label(r, f))
    const col = colF.length ? label(r, colF[0]) : null
    if (col) colItems.set(col.text, col.value)
    // накапливаем на всех уровнях: полная строка, промежуточные итоги (префиксы) и общий итог
    for (let depth = 0; depth <= parts.length; depth++) {
      const prefix = parts.slice(0, depth).map(p => p.text).join(SEP)
      if (depth === parts.length && depth > 0) rowKeys.set(prefix, parts.map(p => p.value))
      for (const ck of col ? [col.text, ''] : ['']) {
        const acc = accOf(`${depth}${SEP}${prefix}${SEP}${SEP}${ck}`)
        vals.forEach((v, i) => add(acc[i], read(r, g.c1 + v.field).value))
      }
    }
  }
  const colKeys = colF.length ? sortKeys(colItems) : []
  // столбцы значений: (подпись столбца или '' для итога) × поля значений
  const valueCols: Array<{ck: string; vi: number; grand: boolean}> = []
  if (colF.length) {
    for (const ck of colKeys) vals.forEach((_, vi) => valueCols.push({ck, vi, grand: false}))
    vals.forEach((_, vi) => valueCols.push({ck: '', vi, grand: true}))
  } else {
    vals.forEach((_, vi) => valueCols.push({ck: '', vi, grand: false}))
  }
  const caption = (vi: number) => labels.caption(vals[vi].agg, fields[vals[vi].field])
  const lead = Math.max(1, rowF.length)
  const out: PivotCell[][] = []
  // шапка; несколько значений без поля столбцов — строка «Значения» сверху, как в Excel
  if (!colF.length && vals.length > 1) {
    const top: PivotCell[] = Array.from({length: lead}, () => ({v: null, kind: 'corner' as const}))
    valueCols.forEach((_, k) => top.push({v: k ? null : labels.values || 'Values', kind: 'header'}))
    out.push(top)
  } else if (colF.length && vals.length > 1) {
    const top: PivotCell[] = Array.from({length: lead}, (_, i) => ({v: i ? null : fields[colF[0]], kind: 'corner'}))
    valueCols.forEach((vc, k) => top.push({v: k % vals.length === 0 ? (vc.grand ? labels.grand : vc.ck) : null, kind: 'header'}))
    out.push(top)
  } else if (colF.length) {
    const top: PivotCell[] = [{v: caption(0), kind: 'corner'}, ...Array.from({length: lead - 1}, () => ({v: null, kind: 'corner' as const}))]
    top.push({v: fields[colF[0]], kind: 'header'})
    for (let k = 1; k < valueCols.length; k++) top.push({v: null, kind: 'header'})
    out.push(top)
  }
  const head: PivotCell[] = rowF.length
    ? rowF.map(f => ({v: fields[f], kind: 'header' as const}))
    : [{v: null, kind: 'header'}]
  for (const vc of valueCols) {
    let v: string
    if (!colF.length) v = caption(vc.vi)
    else if (vals.length > 1) v = caption(vc.vi)
    else v = vc.grand ? labels.grand : vc.ck
    head.push({v, kind: 'header'})
  }
  out.push(head)
  const valueRow = (depth: number, prefix: string, kind: PivotCell['kind']): PivotCell[] =>
    valueCols.map(vc => {
      const acc = cells.get(`${depth}${SEP}${prefix}${SEP}${SEP}${vc.ck}`)
      return {v: result(acc?.[vc.vi], vals[vc.vi].agg), kind: vc.grand && kind === 'value' ? 'subtotal' : kind, vi: vc.vi}
    })
  // строки данных в порядке сортировки; итог по группе — после её строк
  const keys = [...rowKeys.keys()]
  const sortedKeys = keys.sort((a, b) => {
    const pa = a.split(SEP)
    const pb = b.split(SEP)
    const va = rowKeys.get(a)!
    const vb = rowKeys.get(b)!
    for (let i = 0; i < pa.length; i++) {
      if (pa[i] === pb[i]) continue
      const m = new Map<string, unknown>([[pa[i], va[i]], [pb[i], vb[i]]])
      return sortKeys(m)[0] === pa[i] ? -1 : 1
    }
    return 0
  })
  if (rowF.length) {
    let prev: string[] = []
    // итоги закончившихся групп: глубина d — группа по первым d полям (внутренние первыми)
    const closeGroups = (keep: number) => {
      for (let d = rowF.length - 1; d >= Math.max(1, keep + 1); d--) {
        const row: PivotCell[] = Array.from({length: lead}, (_, i) =>
          ({v: i === d - 1 ? `${prev[d - 1]} ${labels.total}` : null, kind: 'subtotal' as const}))
        out.push([...row, ...valueRow(d, prev.slice(0, d).join(SEP), 'subtotal')])
      }
    }
    for (const key of sortedKeys) {
      const parts = key.split(SEP)
      let same = 0
      while (same < prev.length && prev[same] === parts[same]) same++
      if (prev.length) closeGroups(same)
      // подпись группы — только в первой её строке
      const row: PivotCell[] = parts.map((p, i) => ({v: i < same ? null : p, kind: 'label' as const}))
      out.push([...row, ...valueRow(parts.length, key, 'value')])
      prev = parts
    }
    if (prev.length) closeGroups(0)
  }
  const grand: PivotCell[] = Array.from({length: lead}, (_, i) => ({v: i ? null : labels.grand, kind: 'grand' as const}))
  out.push([...grand, ...valueRow(0, '', 'grand')])
  return out
}

const HEAD_BG = '#DDEBF7'
const LINE = {style: 'thin' as const, color: '#9BC2E6'}

/**
 * Сетка сводной -> ячейки и стили листа начиная с (at.r, at.c).
 * numFmt(vi) — формат значения (у суммы/среднего — как у поля источника).
 */
export function pivotOutput(
    grid: PivotCell[][], at: {r: number; c: number}, numFmt: (vi: number) => string | undefined
): {cells: Record<string, string>; styles: Record<string, CellStyles>; area: CellRange} {
  const cells: Record<string, string> = {}
  const styles: Record<string, CellStyles> = {}
  let width = 0
  grid.forEach((line, i) => {
    width = Math.max(width, line.length)
    line.forEach((cell, j) => {
      const id = `${at.r + i}:${at.c + j}`
      if (cell.v !== null && cell.v !== '') {
        // текст, похожий на число или формулу, — с апострофом, чтобы остался текстом
        cells[id] = typeof cell.v === 'number'
          ? String(Number(cell.v.toPrecision(15)))
          : /^[=+\-@']|^\d/.test(cell.v) ? "'" + cell.v : cell.v
      }
      const st: CellStyles = {}
      if (cell.kind === 'header' || cell.kind === 'corner') {
        st.fontWeight = 'bold'
        st.backgroundColor = HEAD_BG
        st.border = {bottom: LINE}
      } else if (cell.kind === 'subtotal') {
        st.fontWeight = 'bold'
      } else if (cell.kind === 'grand') {
        st.fontWeight = 'bold'
        st.backgroundColor = HEAD_BG
        st.border = {top: LINE}
      }
      if (cell.vi !== undefined && typeof cell.v === 'number') {
        const f = numFmt(cell.vi)
        if (f) st.numFmt = f
      }
      if (Object.keys(st).length) styles[id] = st
    })
  })
  return {cells, styles, area: {r1: at.r, c1: at.c, r2: at.r + grid.length - 1, c2: at.c + Math.max(0, width - 1)}}
}
