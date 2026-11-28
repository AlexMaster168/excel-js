// Сводные таблицы в .xlsx: определение кэша (без записей, refreshOnLoad — Excel
// перечитает источник при открытии) и разметка pivotTable в табличной форме:
// поля строк и столбцов, фильтр отчёта (axisPage со скрытыми элементами), группы дат
// (поля кэша с fieldGroup/rangePr, как пишет сам Excel) и доли (showDataAs).
// При импорте разметка разбирается обратно в наше определение.

import {colToLetters, lettersToCol} from '@core/formula/cellRef'
import {serialToParts} from '@core/formula/values'
import type {CellRange, DateUnit, PivotAgg, PivotShow, PivotTable} from '@/redux/types'

const xml = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'

const ref = (g: CellRange) => `${colToLetters(g.c1)}${g.r1 + 1}:${colToLetters(g.c2)}${g.r2 + 1}`

/** Поле источника: уникальные элементы (для полей осей), их тексты и числовой диапазон. */
export interface PivotFieldInfo {
  name: string
  items: Array<string | number>
  /** Текст каждого элемента, как в ячейке (для фильтра отчёта). */
  texts?: string[]
  numeric: boolean
  min?: number
  max?: number
}

/** Можно ли записать сводную «живой». */
export function pivotExportable(p: PivotTable): boolean {
  return p.values.length > 0
}

const UNIT_ORDER: Record<DateUnit, number> = {months: 0, quarters: 1, years: 2}
const SHOW_XML: Record<PivotShow, string> = {total: 'percentOfTotal', col: 'percentOfCol', row: 'percentOfRow'}
const SHOW_OF: Record<string, PivotShow> = {percentOfTotal: 'total', percentOfCol: 'col', percentOfRow: 'row'}

/**
 * Порядок полей в кэше: исходные, затем группы — по базовому полю и от мелкой единицы
 * к крупной (месяцы, кварталы, годы), как у Excel. pos[наш индекс] = индекс в кэше.
 */
function cacheOrder(p: PivotTable, srcCount: number): {order: number[]; pos: number[]} {
  const groups = (p.groups || []).map((g, k) => ({...g, k})).filter(g => g.field < srcCount)
  groups.sort((a, b) => a.field - b.field || UNIT_ORDER[a.by] - UNIT_ORDER[b.by])
  const order = [...Array.from({length: srcCount}, (_, i) => i), ...groups.map(g => srcCount + g.k)]
  const pos: number[] = []
  order.forEach((ext, i) => (pos[ext] = i))
  return {order, pos}
}

const isoDate = (serial: number) => {
  const p = serialToParts(serial)
  return `${p.y}-${String(p.m).padStart(2, '0')}-${String(p.d).padStart(2, '0')}T00:00:00`
}
const dotDate = (serial: number) => {
  const p = serialToParts(serial)
  return `${String(p.d).padStart(2, '0')}.${String(p.m).padStart(2, '0')}.${p.y}`
}

/** Число элементов поля в разметке (у групп — с краевыми «<начало» и «>конец»). */
function itemCount(p: PivotTable, ext: number, srcCount: number, fields: PivotFieldInfo[]): number {
  if (ext < srcCount) return fields[ext].items.length
  return (p.names?.items[ext] || []).length + 2
}

/** xl/pivotCache/pivotCacheDefinitionN.xml (fields — исходные поля источника). */
export function pivotCacheXml(p: PivotTable, sourceSheet: string, fields: PivotFieldInfo[]): string {
  const srcCount = fields.length
  const {order, pos} = cacheOrder(p, srcCount)
  const groups = p.groups || []
  const axis = new Set([...p.rows, ...p.cols, ...(p.filters || []).map(f => f.field)])
  const grouped = new Map<number, number>() // базовое поле -> индекс самой крупной группы в кэше
  order.forEach((ext, i) => {
    if (ext >= srcCount) grouped.set(groups[ext - srcCount].field, i)
  })
  const cf = order.map(ext => {
    if (ext >= srcCount) {
      const g = groups[ext - srcCount]
      const base = fields[g.field]
      const start = base.min ?? 0
      const end = (base.max ?? 0) + 1
      const labels = p.names?.items[ext] || []
      const name = p.names?.fields[ext] || `${g.by} (${base.name})`
      const items = [`<s v="&lt;${dotDate(start)}"/>`, ...labels.map(s => `<s v="${xml(s)}"/>`), `<s v="&gt;${dotDate(end)}"/>`]
      return `<cacheField name="${xml(name)}" numFmtId="0" databaseField="0"><fieldGroup base="${g.field}">` +
        `<rangePr groupBy="${g.by}" startDate="${isoDate(start)}" endDate="${isoDate(end)}"/>` +
        `<groupItems count="${items.length}">${items.join('')}</groupItems></fieldGroup></cacheField>`
    }
    const f = fields[ext]
    const par = grouped.get(ext)
    if (par !== undefined) {
      // поле дат с группами: элементы — даты, ссылка на родительскую группу
      const dates = f.items.filter((v): v is number => typeof v === 'number')
      const items = dates.map(v => `<d v="${isoDate(v)}"/>`).join('')
      return `<cacheField name="${xml(f.name)}" numFmtId="14"><sharedItems containsSemiMixedTypes="0" containsNonDate="0" ` +
        `containsDate="1" containsString="0" minDate="${isoDate(f.min ?? 0)}" maxDate="${isoDate((f.max ?? 0) + 1)}" count="${dates.length}">` +
        `${items}</sharedItems><fieldGroup par="${par}"/></cacheField>`
    }
    let shared: string
    if (axis.has(ext)) {
      const allNum = f.items.length > 0 && f.items.every(v => typeof v === 'number')
      const items = f.items.map(v => (typeof v === 'number' ? `<n v="${v}"/>` : `<s v="${xml(v)}"/>`)).join('')
      shared = allNum
        ? `<sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" minValue="${f.min ?? 0}" maxValue="${f.max ?? 0}" count="${f.items.length}">${items}</sharedItems>`
        : `<sharedItems count="${f.items.length}">${items}</sharedItems>`
    } else if (f.numeric) {
      shared = `<sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" minValue="${f.min ?? 0}" maxValue="${f.max ?? 0}"/>`
    } else {
      shared = '<sharedItems/>'
    }
    return `<cacheField name="${xml(f.name)}" numFmtId="0">${shared}</cacheField>`
  }).join('')
  void pos
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<pivotCacheDefinition ${NS} saveData="0" refreshOnLoad="1" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="0">` +
    `<cacheSource type="worksheet"><worksheetSource ref="${ref(p.source.range)}" sheet="${xml(sourceSheet)}"/></cacheSource>` +
    `<cacheFields count="${order.length}">${cf}</cacheFields></pivotCacheDefinition>`
}

/** Строки шапки и столбцы подписей — как в нашей раскладке (см. pivotLayout). */
export function pivotShape(p: Pick<PivotTable, 'rows' | 'cols' | 'values'>): {header: number; lead: number} {
  const V = p.values.length
  const K = Math.min(3, p.cols.length)
  const levels = K + (V > 1 ? 1 : 0)
  return {header: levels ? 1 + levels : 1, lead: p.rows.length ? p.rows.length : V === 1 && K ? 1 : 0}
}

/** xl/pivotTables/pivotTableN.xml */
export function pivotTableXml(p: PivotTable, cacheId: number, fields: PivotFieldInfo[], dataCaption: (vi: number) => string): string {
  const srcCount = fields.length
  const {order, pos} = cacheOrder(p, srcCount)
  const pages = p.filters || []
  const pageRows = pages.length ? pages.length + 1 : 0
  const full = p.area || {r1: p.at.r, c1: p.at.c, r2: p.at.r + pageRows + 2, c2: p.at.c + 1}
  const shape = pivotShape(p)
  // область таблицы без фильтра отчёта; ширина — по самой таблице
  const area = {...full, r1: full.r1 + pageRows}
  const rowSet = new Set(p.rows)
  const colSet = new Set(p.cols)
  const pageOf = new Map(pages.map(f => [f.field, f]))
  const dataSet = new Set(p.values.map(v => v.field))
  const groupBases = new Set((p.groups || []).map(g => g.field))
  const pf = order.map(ext => {
    const common = 'compact="0" outline="0" showAll="0"'
    const data = dataSet.has(ext) ? ' dataField="1"' : ''
    const count = itemCount(p, ext, srcCount, fields)
    const page = pageOf.get(ext)
    if (rowSet.has(ext) || colSet.has(ext) || page) {
      // у фильтра отчёта невыбранные элементы скрыты (h="1")
      const texts = ext < srcCount
        ? fields[ext].texts || fields[ext].items.map(String)
        : ['', ...(p.names?.items[ext] || []), '']
      const keep = page && page.values.length ? new Set(page.values) : null
      const items = Array.from({length: count}, (_, k) =>
        `<item${keep && !keep.has(texts[k]) ? ' h="1"' : ''} x="${k}"/>`).join('') + '<item t="default"/>'
      const ax = rowSet.has(ext) ? 'axisRow' : colSet.has(ext) ? 'axisCol' : 'axisPage'
      const multi = page ? ' multipleItemSelectionAllowed="1"' : ''
      return `<pivotField axis="${ax}" ${common}${multi}${data}><items count="${count + 1}">${items}</items></pivotField>`
    }
    if (groupBases.has(ext)) {
      const items = Array.from({length: count}, (_, k) => `<item x="${k}"/>`).join('') + '<item t="default"/>'
      return `<pivotField compact="0" numFmtId="14" outline="0" showAll="0"${data}><items count="${count + 1}">${items}</items></pivotField>`
    }
    return `<pivotField ${common}${data}/>`
  }).join('')
  const multi = p.values.length > 1
  const fx = (f: number) => `<field x="${pos[f] ?? f}"/>`
  const rowFields = p.rows.length ? `<rowFields count="${p.rows.length}">${p.rows.map(fx).join('')}</rowFields>` : ''
  const colList = [...p.cols.slice(0, 3).map(f => pos[f] ?? f), ...(multi ? [-2] : [])]
  const colFields = colList.length ? `<colFields count="${colList.length}">${colList.map(f => `<field x="${f}"/>`).join('')}</colFields>` : ''
  const pageFields = pages.length
    ? `<pageFields count="${pages.length}">${pages.map(f => `<pageField fld="${pos[f.field] ?? f.field}" hier="-1"/>`).join('')}</pageFields>`
    : ''
  const dataFields = `<dataFields count="${p.values.length}">` + p.values.map((v, vi) =>
    `<dataField name="${xml(dataCaption(vi))}" fld="${v.field}"${v.agg === 'sum' ? '' : ` subtotal="${v.agg}"`}` +
    `${v.show ? ` showDataAs="${SHOW_XML[v.show]}"` : ''} baseField="0" baseItem="0"${v.show ? ' numFmtId="10"' : ''}/>`
  ).join('') + '</dataFields>'
  const pageAttrs = pages.length ? ` rowPageCount="${pages.length}" colPageCount="1"` : ''
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<pivotTableDefinition ${NS} name="${xml(p.name)}" cacheId="${cacheId}" applyNumberFormats="0" applyBorderFormats="0" ` +
    'applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" ' +
    `dataCaption="${xml(p.names?.values || 'Values')}" ` +
    'updatedVersion="6" minRefreshableVersion="3" useAutoFormatting="1" itemPrintTitles="1" createdVersion="6" indent="0" ' +
    'compact="0" compactData="0" outline="0" outlineData="0" multipleFieldFilters="0">' +
    `<location ref="${ref(area)}" firstHeaderRow="1" firstDataRow="${shape.header}" firstDataCol="${shape.lead}"${pageAttrs}/>` +
    `<pivotFields count="${order.length}">${pf}</pivotFields>${rowFields}${colFields}${pageFields}${dataFields}` +
    '<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/>' +
    '</pivotTableDefinition>'
}

const SUBTOTALS: Record<string, PivotAgg> = {sum: 'sum', count: 'count', countNums: 'count', average: 'average', max: 'max', min: 'min'}
const UNITS: Record<string, DateUnit> = {years: 'years', quarters: 'quarters', months: 'months'}

/** Текст элемента кэша (как в ячейке). */
function itemText(tag: string, attrs: string): string {
  const v = unxml(/\bv="([^"]*)"/.exec(attrs)?.[1] ?? '')
  if (tag === 'm') return ''
  if (tag === 'b') return v === '1' ? 'TRUE' : 'FALSE'
  if (tag === 'd') {
    const m = /^(\d{4})-(\d\d)-(\d\d)/.exec(v)
    return m ? `${m[3]}.${m[2]}.${m[1]}` : v
  }
  return v
}

/** pivotTableDefinition + источник кэша -> наше определение (null — не разобрать). */
export function parsePivot(tableXml: string, cacheXml: string, id: string): PivotTable | null {
  const src = /<worksheetSource\b([^>]*)\/?>/.exec(cacheXml)
  if (!src) return null
  const sref = /\bref="([^"]+)"/.exec(src[1])?.[1]
  const sheet = /\bsheet="([^"]+)"/.exec(src[1])?.[1]
  const loc = /<location\b([^>]*)\/?>/.exec(tableXml)?.[1] || ''
  const locRef = /\bref="([^"]+)"/.exec(loc)?.[1]
  const range = sref ? decode(sref) : null
  const table = locRef ? decode(locRef) : null
  if (!range || !sheet || !table) return null
  const srcCount = range.c2 - range.c1 + 1
  // поля кэша: исходные, затем группы дат; вычисляемые поля не поддерживаем
  const cacheFields = [...cacheXml.matchAll(/<cacheField\b([^>]*?)(?:\/>|>([\s\S]*?)<\/cacheField>)/g)]
  const fieldNames: string[] = []
  const sharedTexts: string[][] = []
  const groups: Array<{field: number; by: DateUnit}> = []
  const items: Record<number, string[]> = {}
  for (const [i, m] of cacheFields.entries()) {
    const attrs = m[1]
    const body = m[2] || ''
    if (/\bformula="/.test(attrs)) return null
    // старая форма группировки (группируется само поле источника) — нашей моделью не выражается
    if (i < srcCount && /<rangePr\b/.test(body)) return null
    fieldNames.push(unxml(/\bname="([^"]*)"/.exec(attrs)?.[1] || `#${i + 1}`))
    const shared = /<sharedItems\b[^>]*>([\s\S]*?)<\/sharedItems>/.exec(body)?.[1] || ''
    sharedTexts.push([...shared.matchAll(/<([smnbde])\b([^>]*)\/?>/g)].map(x => itemText(x[1], x[2])))
    if (i >= srcCount) {
      const base = /<fieldGroup\b[^>]*\bbase="(\d+)"/.exec(body)?.[1]
      const by = UNITS[/<rangePr\b[^>]*\bgroupBy="(\w+)"/.exec(body)?.[1] || '']
      if (base === undefined || !by) return null
      groups.push({field: +base, by})
      const gi = /<groupItems\b[^>]*>([\s\S]*?)<\/groupItems>/.exec(body)?.[1] || ''
      const list = [...gi.matchAll(/<([smnbde])\b([^>]*)\/?>/g)].map(x => itemText(x[1], x[2]))
      sharedTexts[i] = list
      items[i] = list.filter(s => !/^[<>]/.test(s))
    }
  }
  if (cacheFields.length && cacheFields.length !== srcCount + groups.length) return null
  // элементы полей разметки (x -> индекс в кэше, h — скрыт)
  const pivotFields = [...tableXml.matchAll(/<pivotField\b([^>]*?)(?:\/>|>([\s\S]*?)<\/pivotField>)/g)]
  const fieldList = (tag: string) => {
    const m = new RegExp(`<${tag}\\b[^>]*>([\\s\\S]*?)</${tag}>`).exec(tableXml)
    return m ? [...m[1].matchAll(/<field x="(-?\d+)"/g)].map(x => +x[1]).filter(x => x >= 0) : []
  }
  const values = [...tableXml.matchAll(/<dataField\b([^>]*)\/?>/g)].map(m => {
    const show = SHOW_OF[/\bshowDataAs="(\w+)"/.exec(m[1])?.[1] || '']
    return {
      field: Number(/\bfld="(\d+)"/.exec(m[1])?.[1] ?? 0),
      agg: SUBTOTALS[/\bsubtotal="(\w+)"/.exec(m[1])?.[1] || 'sum'] || 'sum',
      ...(show ? {show} : {}),
      caption: unxml(/\bname="([^"]*)"/.exec(m[1])?.[1] || '')
    }
  })
  if (!values.length) return null
  const filters = [...tableXml.matchAll(/<pageField\b([^>]*)\/?>/g)].map(m => {
    const field = Number(/\bfld="(\d+)"/.exec(m[1])?.[1] ?? 0)
    const texts = sharedTexts[field] || []
    const single = /\bitem="(\d+)"/.exec(m[1])?.[1]
    const pfx = pivotFields[field]?.[2] || ''
    const list = [...pfx.matchAll(/<item\b([^>]*)\/?>/g)].map(x => x[1]).filter(a => !/\bt="/.test(a))
    const idx = (a: string) => Number(/\bx="(\d+)"/.exec(a)?.[1] ?? -1)
    let picked: string[] = []
    if (single !== undefined) {
      const x = idx(list[+single] || '')
      picked = [texts[x >= 0 ? x : +single] ?? '']
    } else if (list.some(a => /\bh="1"/.test(a))) {
      picked = list.filter(a => !/\bh="1"/.test(a)).map(a => texts[idx(a)] ?? '')
    }
    return {field, values: picked}
  })
  const pageRows = filters.length ? filters.length + 1 : 0
  const name = unxml(/<pivotTableDefinition\b[^>]*\bname="([^"]*)"/.exec(tableXml)?.[1] || 'PivotTable')
  const dataCaption = /<pivotTableDefinition\b[^>]*\bdataCaption="([^"]*)"/.exec(tableXml)?.[1]
  const at = {r: Math.max(0, table.r1 - pageRows), c: table.c1}
  const area = {r1: at.r, c1: at.c, r2: table.r2, c2: Math.max(table.c2, at.c + (filters.length ? 1 : 0))}
  return {
    id, name, source: {sheet: unxml(sheet), range},
    at, area,
    rows: fieldList('rowFields'), cols: fieldList('colFields').slice(0, 3),
    values: values.map(({caption: _c, ...v}) => v),
    ...(filters.length ? {filters} : {}),
    ...(groups.length ? {groups} : {}),
    names: {fields: fieldNames, captions: values.map(v => v.caption), items, ...(dataCaption ? {values: unxml(dataCaption)} : {})}
  }
}

const unxml = (s: string) => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&')

function decode(a: string): CellRange | null {
  const m = /^\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/i.exec(a.trim())
  if (!m) return null
  const r1 = +m[2] - 1
  const c1 = lettersToCol(m[1])
  const r2 = m[4] ? +m[4] - 1 : r1
  const c2 = m[3] ? lettersToCol(m[3]) : c1
  return {r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2)}
}
