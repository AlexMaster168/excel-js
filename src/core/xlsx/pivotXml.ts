// Сводные таблицы в .xlsx: определение кэша (без записей, refreshOnLoad — Excel
// перечитает источник при открытии) и разметка pivotTable в табличной форме.
// При импорте разметка разбирается обратно в наше определение.

import {colToLetters, lettersToCol} from '@core/formula/cellRef'
import type {CellRange, PivotAgg, PivotTable} from '@/redux/types'

const xml = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')
const NS = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
  'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'

const ref = (g: CellRange) => `${colToLetters(g.c1)}${g.r1 + 1}:${colToLetters(g.c2)}${g.r2 + 1}`

/** Значения поля источника: уникальные элементы (для полей осей) и числовой диапазон. */
export interface PivotFieldInfo {
  name: string
  items: Array<string | number>
  numeric: boolean
  min?: number
  max?: number
}

/** Можно ли записать сводную «живой» (фильтр отчёта пишем только значениями). */
export function pivotExportable(p: PivotTable): boolean {
  return !p.filters?.length && p.values.length > 0
}

/** xl/pivotCache/pivotCacheDefinitionN.xml */
export function pivotCacheXml(p: PivotTable, sourceSheet: string, fields: PivotFieldInfo[]): string {
  const axis = new Set([...p.rows, ...p.cols])
  const cf = fields.map((f, i) => {
    let shared: string
    if (axis.has(i)) {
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
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<pivotCacheDefinition ${NS} saveData="0" refreshOnLoad="1" createdVersion="6" refreshedVersion="6" minRefreshableVersion="3" recordCount="0">` +
    `<cacheSource type="worksheet"><worksheetSource ref="${ref(p.source.range)}" sheet="${xml(sourceSheet)}"/></cacheSource>` +
    `<cacheFields count="${fields.length}">${cf}</cacheFields></pivotCacheDefinition>`
}

/** xl/pivotTables/pivotTableN.xml */
export function pivotTableXml(p: PivotTable, cacheId: number, fields: PivotFieldInfo[], dataCaption: (agg: PivotAgg, field: string) => string): string {
  const area = p.area || {r1: p.at.r, c1: p.at.c, r2: p.at.r + 2, c2: p.at.c + 1}
  const rowSet = new Set(p.rows)
  const colSet = new Set(p.cols)
  const dataSet = new Set(p.values.map(v => v.field))
  const pf = fields.map((f, i) => {
    const common = 'compact="0" outline="0" showAll="0"'
    if (rowSet.has(i) || colSet.has(i)) {
      const items = f.items.map((_, k) => `<item x="${k}"/>`).join('') + '<item t="default"/>'
      return `<pivotField axis="${rowSet.has(i) ? 'axisRow' : 'axisCol'}" ${common}${dataSet.has(i) ? ' dataField="1"' : ''}><items count="${f.items.length + 1}">${items}</items></pivotField>`
    }
    return `<pivotField ${common}${dataSet.has(i) ? ' dataField="1"' : ''}/>`
  }).join('')
  const multi = p.values.length > 1
  // строки шапки: поле столбцов или несколько значений дают вторую строку
  const headerRows = p.cols.length || multi ? 2 : 1
  const rowFields = p.rows.length ? `<rowFields count="${p.rows.length}">${p.rows.map(f => `<field x="${f}"/>`).join('')}</rowFields>` : ''
  const colList = [...p.cols, ...(multi ? [-2] : [])]
  const colFields = colList.length ? `<colFields count="${colList.length}">${colList.map(f => `<field x="${f}"/>`).join('')}</colFields>` : ''
  const dataFields = `<dataFields count="${p.values.length}">` + p.values.map(v =>
    `<dataField name="${xml(dataCaption(v.agg, fields[v.field]?.name || ''))}" fld="${v.field}"${v.agg === 'sum' ? '' : ` subtotal="${v.agg}"`} baseField="0" baseItem="0"/>`
  ).join('') + '</dataFields>'
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    `<pivotTableDefinition ${NS} name="${xml(p.name)}" cacheId="${cacheId}" applyNumberFormats="0" applyBorderFormats="0" ` +
    'applyFontFormats="0" applyPatternFormats="0" applyAlignmentFormats="0" applyWidthHeightFormats="1" dataCaption="Values" ' +
    'updatedVersion="6" minRefreshableVersion="3" useAutoFormatting="1" itemPrintTitles="1" createdVersion="6" indent="0" ' +
    'compact="0" compactData="0" outline="0" outlineData="0" multipleFieldFilters="0">' +
    `<location ref="${ref(area)}" firstHeaderRow="1" firstDataRow="${headerRows}" firstDataCol="${Math.max(1, p.rows.length)}"/>` +
    `<pivotFields count="${fields.length}">${pf}</pivotFields>${rowFields}${colFields}${dataFields}` +
    '<pivotTableStyleInfo name="PivotStyleLight16" showRowHeaders="1" showColHeaders="1" showRowStripes="0" showColStripes="0" showLastColumn="1"/>' +
    '</pivotTableDefinition>'
}

const SUBTOTALS: Record<string, PivotAgg> = {sum: 'sum', count: 'count', countNums: 'count', average: 'average', max: 'max', min: 'min'}

/** pivotTableDefinition + источник кэша -> наше определение (null — не разобрать). */
export function parsePivot(tableXml: string, cacheXml: string, id: string): PivotTable | null {
  const src = /<worksheetSource\b([^>]*)\/?>/.exec(cacheXml)
  if (!src) return null
  const sref = /\bref="([^"]+)"/.exec(src[1])?.[1]
  const sheet = /\bsheet="([^"]+)"/.exec(src[1])?.[1]
  const loc = /<location\b[^>]*\bref="([^"]+)"/.exec(tableXml)?.[1]
  const range = sref ? decode(sref) : null
  const area = loc ? decode(loc) : null
  if (!range || !sheet || !area) return null
  const fieldList = (tag: string) => {
    const m = new RegExp(`<${tag}\\b[^>]*>([\\s\\S]*?)</${tag}>`).exec(tableXml)
    return m ? [...m[1].matchAll(/<field x="(-?\d+)"/g)].map(x => +x[1]).filter(x => x >= 0) : []
  }
  const values = [...tableXml.matchAll(/<dataField\b([^>]*)\/?>/g)].map(m => ({
    field: Number(/\bfld="(\d+)"/.exec(m[1])?.[1] ?? 0),
    agg: SUBTOTALS[/\bsubtotal="(\w+)"/.exec(m[1])?.[1] || 'sum'] || 'sum'
  }))
  if (!values.length) return null
  const name = unxml(/<pivotTableDefinition\b[^>]*\bname="([^"]*)"/.exec(tableXml)?.[1] || 'PivotTable')
  return {
    id, name, source: {sheet: unxml(sheet), range},
    at: {r: area.r1, c: area.c1}, area,
    rows: fieldList('rowFields'), cols: fieldList('colFields').slice(0, 1), values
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

