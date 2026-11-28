// Сводная таблица: группировка строк источника по полям строк/столбцов и агрегаты
// значений. Раскладка табличная, как в Excel: поля строк — отдельные столбцы,
// промежуточные итоги по внешним полям строк и столбцов, общие итоги, фильтр отчёта
// над таблицей, группы дат (годы, кварталы, месяцы) и «дополнительные вычисления»
// (% от общего итога, от итога столбца, от итога строки).

import {serialToParts} from '@core/formula/values'
import type {CellRange, CellStyles, DateUnit, PivotAgg, PivotTable} from '@/redux/types'

export interface PivotCell {
  v: string | number | null
  kind: 'corner' | 'header' | 'label' | 'value' | 'subtotal' | 'grand' | 'page' | 'pageValue'
  /** Номер значения (для формата): индекс в def.values. */
  vi?: number
  /** Доля (формат 0.00%). */
  pct?: boolean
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
  /** Имя поля группы дат: «Годы (Дата)». */
  unit?: (by: DateUnit, field: string) => string
  /** Короткое имя месяца (1–12) и квартала (1–4). */
  month?: (m: number) => string
  quarter?: (q: number) => string
  /** Фильтр отчёта: все элементы и несколько элементов. */
  all?: string
  multiple?: string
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

const isBlank = (v: unknown) => v === '' || v === null || v === undefined

/** Сравнение подписей: пустые в конце, числа по значению и раньше текста, текст по алфавиту. */
function cmpItem(ta: string, va: unknown, tb: string, vb: unknown): number {
  if (ta === tb) return 0
  const ba = isBlank(va)
  const bb = isBlank(vb)
  if (ba !== bb) return ba ? 1 : -1
  if (typeof va === 'number' && typeof vb === 'number') return va - vb
  if (typeof va === 'number') return -1
  if (typeof vb === 'number') return 1
  return ta.localeCompare(tb)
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

type Def = Pick<PivotTable, 'source' | 'rows' | 'cols' | 'values' | 'filters' | 'groups'>

/** Поля: исходные, затем поля групп дат (как в кэше Excel), и чтение их элементов. */
function fieldModel(def: Def, read: PivotReader, labels: PivotLabels) {
  const g = def.source.range
  const src = pivotFields(g, read)
  const groups = (def.groups || []).filter(x => x.field < src.length)
  const unit = labels.unit || ((by: DateUnit, f: string) => `${by} (${f})`)
  const month = labels.month || ((m: number) => String(m))
  const quarter = labels.quarter || ((q: number) => `Q${q}`)
  const fields = [...src, ...groups.map(x => unit(x.by, src[x.field]))]
  /** Исходный текст ('' — пусто) и значение для сортировки. */
  const raw = (r: number, f: number): {text: string; value: unknown} => {
    if (f < src.length) {
      const d = read(r, g.c1 + f)
      return {text: d.text, value: d.text === '' ? '' : d.value}
    }
    const gr = groups[f - src.length]
    if (!gr) return {text: '', value: ''}
    const v = read(r, g.c1 + gr.field).value
    if (typeof v !== 'number' || !isFinite(v)) return {text: '', value: ''}
    const p = serialToParts(v)
    if (gr.by === 'years') return {text: String(p.y), value: p.y}
    if (gr.by === 'quarters') {
      const q = Math.ceil(p.m / 3)
      return {text: quarter(q), value: q}
    }
    return {text: month(p.m), value: p.m}
  }
  /** Полный список элементов поля группы (для кэша): месяцы и кварталы — все, годы — из данных. */
  const groupItems = (k: number): string[] => {
    const gr = groups[k]
    if (gr.by === 'months') return Array.from({length: 12}, (_, i) => month(i + 1))
    if (gr.by === 'quarters') return [1, 2, 3, 4].map(quarter)
    const years = new Set<number>()
    for (let r = g.r1 + 1; r <= g.r2; r++) {
      const v = read(r, g.c1 + gr.field).value
      if (typeof v === 'number' && isFinite(v)) years.add(serialToParts(v).y)
    }
    return [...years].sort((a, b) => a - b).map(String)
  }
  return {src, groups, fields, raw, groupItems}
}

/** Все поля сводной (исходные и группы дат). */
export function pivotFieldNames(def: Def, read: PivotReader, labels: PivotLabels): string[] {
  return fieldModel(def, read, labels).fields
}

/** Уникальные значения поля (исходный текст, '' — пусто) в порядке сводной — для фильтра. */
export function pivotItems(def: Def, read: PivotReader, labels: PivotLabels, field: number): string[] {
  const m = fieldModel(def, read, labels)
  const g = def.source.range
  const seen = new Map<string, unknown>()
  for (let r = g.r1 + 1; r <= g.r2; r++) {
    const d = m.raw(r, field)
    if (!seen.has(d.text)) seen.set(d.text, d.value)
  }
  return [...seen.keys()].sort((a, b) => cmpItem(a, seen.get(a), b, seen.get(b)))
}

/** Подписи, нужные для записи живой сводной в файл. */
export interface PivotNames {
  /** Все поля: исходные, затем группы дат. */
  fields: string[]
  /** Подписи значений («Сумма по полю Цена»). */
  captions: string[]
  /** Элементы полей групп по индексу поля. */
  items: Record<number, string[]>
  /** Подпись псевдополя «Значения». */
  values?: string
}

/** Сетка сводной (с фильтром отчёта сверху) и подписи для файла. */
export function pivotLayout(def: Def, read: PivotReader, labels: PivotLabels): {grid: PivotCell[][]; names: PivotNames} {
  const g = def.source.range
  const m = fieldModel(def, read, labels)
  const {fields} = m
  const n = fields.length
  const rowF = def.rows.filter(f => f < n)
  const colF = def.cols.filter(f => f < n).slice(0, 3)
  const vals = def.values.filter(v => v.field < m.src.length)
  const filters = (def.filters || []).filter(f => f.field < n)
  // подписи значений уникальны, как в Excel: повтор получает номер («…2»)
  const captionList: string[] = []
  for (const v of vals) {
    const base = labels.caption(v.agg, fields[v.field])
    let c = base
    for (let k = 2; captionList.includes(c); k++) c = `${base}${k}`
    captionList.push(c)
  }
  const caption = (vi: number) => captionList[vi]
  const items: Record<number, string[]> = {}
  m.groups.forEach((_, k) => (items[m.src.length + k] = m.groupItems(k)))
  const names: PivotNames = {fields, captions: vals.map((_, vi) => caption(vi)), items, ...(labels.values ? {values: labels.values} : {})}
  if (!vals.length) return {grid: [[{v: null, kind: 'corner'}]], names}
  const label = (r: number, f: number) => {
    const d = m.raw(r, f)
    return {text: d.text === '' ? labels.blank : d.text, value: d.value}
  }
  const SEP = '\u0001'
  type Key = {texts: string[]; values: unknown[]}
  const rowKeys = new Map<string, Key>()
  const colKeys = new Map<string, Key>()
  const cells = new Map<string, Acc[]>()
  const keyOf = (dr: number, rp: string, dc: number, cp: string) => `${dr}${SEP}${rp}${SEP}${SEP}${dc}${SEP}${cp}`
  for (let r = g.r1 + 1; r <= g.r2; r++) {
    // полностью пустые строки источника пропускаем
    let empty = true
    for (let c = g.c1; c <= g.c2 && empty; c++) if (read(r, c).text !== '') empty = false
    if (empty) continue
    if (filters.some(f => f.values.length > 0 && !f.values.includes(m.raw(r, f.field).text))) continue
    const rp = rowF.map(f => label(r, f))
    const cp = colF.map(f => label(r, f))
    if (rp.length) rowKeys.set(rp.map(p => p.text).join(SEP), {texts: rp.map(p => p.text), values: rp.map(p => p.value)})
    if (cp.length) colKeys.set(cp.map(p => p.text).join(SEP), {texts: cp.map(p => p.text), values: cp.map(p => p.value)})
    // накапливаем на всех уровнях строк × столбцов: полные ключи, промежуточные и общие итоги
    for (let dr = 0; dr <= rp.length; dr++) {
      const rk = rp.slice(0, dr).map(p => p.text).join(SEP)
      for (let dc = 0; dc <= cp.length; dc++) {
        const key = keyOf(dr, rk, dc, cp.slice(0, dc).map(p => p.text).join(SEP))
        let acc = cells.get(key)
        if (!acc) cells.set(key, (acc = vals.map(newAcc)))
        const a = acc
        vals.forEach((v, i) => add(a[i], read(r, g.c1 + v.field).value))
      }
    }
  }
  const sorted = (keys: Map<string, Key>) => [...keys.values()].sort((a, b) => {
    for (let i = 0; i < a.texts.length; i++) {
      const d = cmpItem(a.texts[i], a.values[i], b.texts[i], b.values[i])
      if (d) return d
    }
    return 0
  }).map(k => k.texts)
  /** Ключи в порядке вывода с итогами закончившихся групп (внутренние первыми). */
  const withTotals = (list: string[][], depth: number) => {
    const out: Array<{depth: number; parts: string[]; kind: 'leaf' | 'sub'; same: number}> = []
    let prev: string[] = []
    const close = (keep: number) => {
      for (let d = depth - 1; d >= Math.max(1, keep + 1); d--) out.push({depth: d, parts: prev.slice(0, d), kind: 'sub', same: 0})
    }
    for (const parts of list) {
      let same = 0
      while (same < prev.length && prev[same] === parts[same]) same++
      if (prev.length) close(same)
      out.push({depth, parts, kind: 'leaf', same})
      prev = parts
    }
    if (prev.length) close(0)
    return out
  }
  const K = colF.length
  const R = rowF.length
  const V = vals.length
  type ColD = {depth: number; parts: string[]; kind: 'leaf' | 'sub' | 'grand'}
  const colDs: ColD[] = K
    ? [...withTotals(sorted(colKeys), K), {depth: 0, parts: [], kind: 'grand'}]
    : [{depth: 0, parts: [], kind: 'leaf'}]
  const cols = colDs.flatMap(cd => vals.map((_, vi) => ({cd, vi})))
  // столбец подписей строк; без полей строк он есть только при одном значении и полях столбцов
  const lead = R ? R : V === 1 && K ? 1 : 0
  const levels = K + (V > 1 ? 1 : 0)
  const head = (v: string | null): PivotCell => ({v, kind: 'header'})
  const corner = (): PivotCell[] => Array.from({length: lead}, () => ({v: null, kind: 'corner' as const}))
  const out: PivotCell[][] = []
  // фильтр отчёта: «поле | выбор» над таблицей и пустая строка, как в Excel
  if (filters.length) {
    for (const f of filters) {
      const pick = !f.values.length ? labels.all || '(All)'
        : f.values.length === 1 ? f.values[0] || labels.blank : labels.multiple || '(Multiple Items)'
      out.push([{v: fields[f.field], kind: 'page'}, {v: pick, kind: 'pageValue'}])
    }
    out.push([])
  }
  if (!levels) {
    out.push([...rowF.map(f => head(fields[f])), ...cols.map(c => head(caption(c.vi)))])
  } else {
    // строка названий полей столбцов (и «Значения»); подпись единственного значения — в углу
    const top = corner()
    if (V === 1 && R) top[0] = {v: caption(0), kind: 'corner'}
    const colNames = [...colF.map(f => fields[f]), ...(V > 1 ? [labels.values || 'Values'] : [])]
    cols.forEach((_, k) => top.push(head(k < colNames.length ? colNames[k] : null)))
    out.push(top)
    for (let L = 0; L < levels; L++) {
      const line = corner()
      if (L === levels - 1) rowF.forEach((f, i) => (line[i] = head(fields[f])))
      cols.forEach(({cd, vi}, k) => {
        let v: string | null = null
        if (L < K) {
          if (cd.kind === 'grand') {
            if (L === 0) v = V > 1 ? `${labels.total} ${caption(vi)}` : labels.grand
          } else if (cd.kind === 'sub') {
            if (L === cd.depth - 1) v = V > 1 ? `${cd.parts[L]} ${caption(vi)}` : `${cd.parts[L]} ${labels.total}`
          } else {
            // подпись элемента — в первом столбце его группы
            const pre = cd.parts.slice(0, L + 1).join(SEP)
            const prev = cols[k - 1]
            if (!prev || prev.cd.kind !== 'leaf' || prev.cd.parts.slice(0, L + 1).join(SEP) !== pre) v = cd.parts[L]
          }
        } else if (cd.kind === 'leaf') {
          v = caption(vi)
        }
        line.push(head(v))
      })
      out.push(line)
    }
  }
  const get = (dr: number, rp: string[], dc: number, cp: string[], vi: number) =>
    result(cells.get(keyOf(dr, rp.join(SEP), dc, cp.join(SEP)))?.[vi], vals[vi].agg)
  const valueRow = (dr: number, rp: string[], kind: PivotCell['kind']): PivotCell[] =>
    cols.map(({cd, vi}) => {
      let v = get(dr, rp, cd.depth, cd.parts, vi)
      const show = vals[vi].show
      if (show) {
        // как в Excel: пустое пересечение в долях — 0 %
        const base = show === 'total' ? get(0, [], 0, [], vi)
          : show === 'col' ? get(0, [], cd.depth, cd.parts, vi)
            : get(dr, rp, 0, [], vi)
        v = base ? (v ?? 0) / base : null
      }
      return {
        v, vi, ...(show ? {pct: true} : {}),
        kind: kind === 'value' ? (cd.kind === 'leaf' ? 'value' : 'subtotal') : kind
      }
    })
  if (R) {
    for (const rd of withTotals(sorted(rowKeys), R)) {
      if (rd.kind === 'sub') {
        const lab: PivotCell[] = Array.from({length: lead}, (_, i) =>
          ({v: i === rd.depth - 1 ? `${rd.parts[rd.depth - 1]} ${labels.total}` : null, kind: 'subtotal' as const}))
        out.push([...lab, ...valueRow(rd.depth, rd.parts, 'subtotal')])
        continue
      }
      // подпись группы — только в первой её строке
      const lab: PivotCell[] = rd.parts.map((p, i) => ({v: i < rd.same ? null : p, kind: 'label' as const}))
      out.push([...lab, ...valueRow(R, rd.parts, 'value')])
    }
  }
  // без полей строк единственная строка данных подписана названием значения
  const grand: PivotCell[] = Array.from({length: lead}, (_, i) =>
    ({v: i ? null : R ? labels.grand : caption(0), kind: 'grand' as const}))
  out.push([...grand, ...valueRow(0, [], 'grand')])
  return {grid: out, names}
}

/** Строит сетку сводной таблицы. */
export function buildPivot(def: Def, read: PivotReader, labels: PivotLabels): PivotCell[][] {
  return pivotLayout(def, read, labels).grid
}

/** Сколько строк над таблицей занимает фильтр отчёта (поля и пустая строка). */
export function pageRows(p: Pick<PivotTable, 'filters'>): number {
  return p.filters?.length ? p.filters.length + 1 : 0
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
      if (cell.kind === 'header' || cell.kind === 'corner' || cell.kind === 'page') {
        st.fontWeight = 'bold'
        st.backgroundColor = HEAD_BG
        st.border = {bottom: LINE}
      } else if (cell.kind === 'subtotal') {
        st.fontWeight = 'bold'
      } else if (cell.kind === 'grand') {
        st.fontWeight = 'bold'
        st.backgroundColor = HEAD_BG
        st.border = {top: LINE}
      } else if (cell.kind === 'pageValue') {
        st.border = {bottom: LINE}
      }
      if (cell.vi !== undefined && typeof cell.v === 'number') {
        const f = cell.pct ? '0.00%' : numFmt(cell.vi)
        if (f) st.numFmt = f
      }
      if (Object.keys(st).length) styles[id] = st
    })
  })
  return {cells, styles, area: {r1: at.r, c1: at.c, r2: at.r + grid.length - 1, c2: at.c + Math.max(0, width - 1)}}
}
