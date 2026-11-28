// Импорт .xlsx (ExcelJS: значения, формулы, стили, форматы, объединения, размеры,
// закрепление областей), .xls/.ods (SheetJS) и .csv (свой парсер).

import {emptySheet} from '@/redux/initialState'
import {defaultCols, defaultRows} from '@/constants'
import type {
  CFRule, CFStyle, CellRange, ColumnFilter, PivotTable, SparklineGroup, CellStyles, ChartObject, CompareOperator, DataValidation, NamedRange, SheetState
} from '@/redux/types'
import {createEvaluator, mayReturnArray} from '@core/formula/evaluator'
import {parseFormula} from '@core/formula/parser'
import type {Node} from '@core/formula/parser'
import {FUNCTIONS} from '@core/formula/functions'
import {translateFormula} from '@core/formula/refShift'
import {FormulaError, rawToValue, serialToParts} from '@core/formula/values'
import type {CellValue} from '@core/formula/values'
import {lettersToCol} from '@core/formula/cellRef'
import {decodeText, parseCsv} from '@core/xlsx/csv'
import {fromExcelStyle} from '@core/xlsx/styles'
import type {DefaultFont, XStyle} from '@core/xlsx/styles'
import {parseThemeColors, resolveColor} from '@core/xlsx/theme'
import type {XlsxColor} from '@core/xlsx/theme'
import {parseFilterColumn} from '@core/format/filter'
import {parsePivot} from '@core/xlsx/pivotXml'
import {ICON_SETS, isIconSet} from '@core/format/icons'
import type {IconSetName} from '@core/format/icons'
import {parseChartXml, parseDrawingXml, parseRels, parseSheetRange, resolvePath} from '@core/xlsx/charts'
import type {ParsedChart, ParsedAnchor} from '@core/xlsx/charts'
import {loadExcelJS, loadXlsx} from '@core/xlsx/lib'
import type {XlsxLib} from '@core/xlsx/lib'

// Предохранители: хранилище и рендер рассчитаны на сотни тысяч ячеек, не на миллионы.
export const MAX_ROWS = 50000
export const MAX_COLS = 500
export const MAX_CELLS = 1500000

/** Предупреждение импорта: ключ перевода + параметры. */
export interface ImportWarning {
  key: string
  params?: Record<string, string | number>
}

export interface ImportResult {
  title: string
  sheets: SheetState[]
  warnings: ImportWarning[]
  /** Именованные диапазоны книги. */
  names?: NamedRange[]
}

const EPOCH = Date.UTC(1899, 11, 30)
const DAY = 86400000
const pad = (n: number) => String(n).padStart(2, '0')

/** Серийный номер даты -> канонический текст "дд.мм.гггг[ чч:мм[:сс]]". */
export function serialToDateText(serial: number): string {
  const p = serialToParts(serial)
  const date = `${pad(p.d)}.${pad(p.m)}.${p.y}`
  if (Math.abs(serial - Math.round(serial)) < 1 / 86400 / 2) return date
  const time = `${pad(p.h)}:${pad(p.mi)}` + (p.s ? `:${pad(p.s)}` : '')
  return serial < 1 ? time : `${date} ${time}`
}

/** Текст, который ячейка должна хранить как строку (не число/дата/формула). */
export function textToRaw(text: string): string {
  const t = text.replace(/\r\n?/g, '\n')
  if (t === '') return ''
  if (t.startsWith('=') || t.startsWith("'") || typeof rawToValue(t) !== 'string') {
    return "'" + t
  }
  return t
}

function numberToRaw(n: number): string {
  // убираем хвосты двоичной арифметики (0.30000000000000004)
  return String(Number(n.toPrecision(15)))
}

/** Имена книги, известные при импорте (для проверки формул). */
let knownNames = new Set<string>()

/**
 * Формулу можно оставить живой: все функции и листы известны. local — переменные
 * LET и параметры LAMBDA, видимые в этом месте формулы.
 */
function supportedFormula(node: Node, sheetNames: Set<string>, unknown: Set<string>, local: Set<string> = new Set()): boolean {
  const sub = (n: Node, scope = local) => supportedFormula(n, sheetNames, unknown, scope)
  switch (node.k) {
    case 'ii':
      return sub(node.a)
    case 'spill':
      return node.sheet === undefined || sheetNames.has(node.sheet.toLowerCase())
    case 'invoke':
      return [node.fn, ...node.args].map(n => sub(n)).every(Boolean)
    case 'call': {
      const up = node.name.toUpperCase()
      let scope = local
      if (up === 'LET' || up === 'LAMBDA') {
        // имена-параметры — не ссылки на имена книги
        scope = new Set(local)
        let ok = true
        node.args.forEach((a, i) => {
          const last = i === node.args.length - 1
          const isName = up === 'LAMBDA' ? !last : i % 2 === 0 && !last
          if (isName && a.k === 'name') scope.add(a.name.toUpperCase())
          else ok = sub(a, scope) && ok
        })
        return ok
      }
      let ok = !!FUNCTIONS[node.name] || local.has(up) || knownNames.has(up)
      if (!ok) unknown.add(node.name)
      for (const a of node.args) ok = sub(a) && ok
      return ok
    }
    case 'name':
      if (local.has(node.name.toUpperCase()) || knownNames.has(node.name.toUpperCase())) return true
      unknown.add(node.name)
      return false
    case 'ref':
    case 'range':
      return node.sheet === undefined || sheetNames.has(node.sheet.toLowerCase())
    case 'un':
    case 'pct':
      return sub(node.a)
    case 'bin':
      return sub(node.a) && sub(node.b)
    case 'array':
      return node.rows.every(r => r.every(n => sub(n)))
    default:
      return true
  }
}

const VOLATILE = /\b(TODAY|NOW|RAND|RANDBETWEEN|OFFSET|INDIRECT)\s*\(/i

function sameValue(ours: CellValue, theirs: CellValue): boolean {
  if (theirs instanceof FormulaError || ours instanceof FormulaError) {
    if (!(theirs instanceof FormulaError && ours instanceof FormulaError)) return false
    // #SPILL!/#CALC! Excel хранит в кэше как #VALUE! (плюс метаданные)
    return theirs.code === ours.code || (theirs.code === 'VALUE' && (ours.code === 'SPILL' || ours.code === 'CALC'))
  }
  if (typeof theirs === 'number') {
    const x = typeof ours === 'number' ? ours : ours === null ? 0 : NaN
    return Math.abs(x - theirs) <= 1e-9 * Math.max(1, Math.abs(x), Math.abs(theirs))
  }
  if (theirs === null || theirs === '') return ours === null || ours === '' || ours === 0
  return ours === theirs
}

interface Pending {
  sheet: number
  id: string
  cached: CellValue
  cachedRaw: string
  /** Обычная (не массивная) формула старого Excel: разлива быть не должно. */
  legacy?: boolean
}

/** «=A1:A3*2» из старого файла -> «=@(A1:A3*2)»: неявное пересечение вместо разлива. */
function withIntersection(raw: string): string {
  const body = raw.slice(1)
  return /^(?:(?:'[^']+'|[^!(]+)!)?\$?[A-Za-z]{1,3}\$?\d+:\$?[A-Za-z]{1,3}\$?\d+$/.test(body)
    ? '=@' + body
    : '=@(' + body + ')'
}

/**
 * Формулы, которые наш движок считает иначе, чем Excel, заменяем значением из файла —
 * лучше верные данные, чем «живая» неверная формула.
 */
function verifyFormulas(sheets: SheetState[], pending: Pending[], names: NamedRange[] = []): number {
  let replaced = 0
  // старые формулы, которые наш движок разлил бы, получают неявное пересечение (как в Excel 365)
  const legacy = pending.filter(p => p.legacy)
  if (legacy.length) {
    const lookup = new Map(names.map(n => [n.name.toUpperCase(), n.ref]))
    const ev = createEvaluator(sheets, names)
    for (const p of legacy) {
      const raw = sheets[p.sheet].dataState[p.id]
      if (!raw) continue
      try {
        if (!mayReturnArray(parseFormula(raw.slice(1)), n => lookup.get(n.toUpperCase()))) continue
      } catch {
        continue
      }
      const [r, c] = p.id.split(':').map(Number)
      if (ev.spillRangeOf(p.sheet, r, c)) sheets[p.sheet].dataState[p.id] = withIntersection(raw)
    }
  }
  const left = pending.filter(p => !VOLATILE.test(sheets[p.sheet].dataState[p.id] || ''))
  for (let pass = 0; pass < 4 && left.length; pass++) {
    const ev = createEvaluator(sheets, names)
    let changed = false
    for (let i = left.length - 1; i >= 0; i--) {
      const p = left[i]
      const [r, c] = p.id.split(':').map(Number)
      if (!sameValue(ev.cell(p.sheet, r, c), p.cached)) {
        sheets[p.sheet].dataState[p.id] = p.cachedRaw
        left.splice(i, 1)
        replaced++
        changed = true
      }
    }
    if (!changed) break
  }
  return replaced
}

function decodeRef(ref: string): CellRange | null {
  const m = /^\$?([A-Z]+)\$?(\d+)(?::\$?([A-Z]+)\$?(\d+))?$/i.exec(ref.trim())
  if (!m) return null
  const r1 = +m[2] - 1
  const c1 = lettersToCol(m[1])
  const r2 = m[4] ? +m[4] - 1 : r1
  const c2 = m[3] ? lettersToCol(m[3]) : c1
  return {r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2)}
}

// ---------------- ExcelJS ----------------

/* eslint-disable @typescript-eslint/no-explicit-any */
type AnyCell = any
type AnyWs = any

/** Значение «как в файле» -> наше значение (для сравнения с результатом движка). */
function resultValue(res: unknown): {value: CellValue; raw: string} {
  if (res === undefined || res === null) return {value: null, raw: ''}
  if (typeof res === 'number') return {value: res, raw: numberToRaw(res)}
  if (typeof res === 'boolean') return {value: res, raw: res ? 'TRUE' : 'FALSE'}
  if (res instanceof Date) {
    const serial = (res.getTime() - EPOCH) / DAY
    return {value: serial, raw: serialToDateText(serial)}
  }
  if (typeof res === 'object' && res && 'error' in res) {
    const text = String((res as {error: string}).error)
    return {value: rawToValue(text), raw: text}
  }
  const text = String(res)
  return {value: text, raw: textToRaw(text)}
}

function richText(v: {richText?: Array<{text: string}>}): string {
  return (v.richText || []).map(r => r.text).join('')
}

interface SheetExtras {
  /** Проверка данных прямо из XML (ExcelJS портит формулы-ссылки). */
  validations: DataValidation[]
  charts: Array<ParsedChart & ParsedAnchor>
  /** Отборы автофильтра: номер столбца внутри диапазона -> значения ('' — пустые). */
  filters: Map<number, ColumnFilter>
  /** Цвета отрицательных гистограмм из x14-расширения: диапазон -> цвет. */
  negativeBars: Map<string, string>
  /** Спарклайны из x14-расширения. */
  sparklines: SparklineGroup[]
  /** Сводные таблицы (определения из pivotTable + pivotCacheDefinition). */
  pivots: PivotTable[]
}

interface ZipExtras {
  font: DefaultFont
  names: NamedRange[]
  sheets: Map<string, SheetExtras>
}

const unxml = (s: string) => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'").replace(/&amp;/g, '&')

/**
 * То, что ExcelJS не читает: шрифт «Обычного» стиля, именованные диапазоны,
 * графики (DrawingML) и отборы автофильтра.
 */
async function readZipExtras(buffer: ArrayBuffer, warnings: ImportWarning[]): Promise<ZipExtras> {
  const out: ZipExtras = {font: {name: 'Calibri', size: 11}, names: [], sheets: new Map()}
  let zip
  try {
    const JSZip = (await import('jszip')).default
    zip = await JSZip.loadAsync(buffer)
  } catch {
    return out
  }
  const read = (path: string) => zip.file(path)?.async('string') ?? Promise.resolve(undefined)
  // цвета dxf-стилей: на них ссылается фильтр по цвету
  const dxfColors: Array<{fill?: string; font?: string}> = []
  try {
    const xml = await read('xl/styles.xml')
    const dxfs = xml && /<dxfs\b[^>]*>([\s\S]*?)<\/dxfs>/.exec(xml)
    for (const d of dxfs ? dxfs[1].matchAll(/<dxf>([\s\S]*?)<\/dxf>/g) : []) {
      const rgb = (re: RegExp) => {
        const m = re.exec(d[1])
        return m ? '#' + m[1].slice(-6).toUpperCase() : undefined
      }
      const fill = /<patternFill\b[^>]*patternType="none"/.test(d[1]) ? 'none'
        : rgb(/<fill>[\s\S]*?<(?:bgColor|fgColor)\b[^>]*rgb="([0-9A-Fa-f]{6,8})"/)
      dxfColors.push({fill, font: rgb(/<font>[\s\S]*?<color\b[^>]*rgb="([0-9A-Fa-f]{6,8})"/)})
    }
    const font = xml && /<fonts[^>]*>\s*<font\b[^>]*>([\s\S]*?)<\/font>/.exec(xml)
    if (font) {
      const size = /<sz val="([\d.]+)"/.exec(font[1])
      const name = /<name val="([^"]+)"/.exec(font[1])
      out.font = {name: name ? name[1] : 'Calibri', size: size ? Number(size[1]) : 11}
    }
  } catch {
    // шрифт по умолчанию
  }
  const wbXml = await read('xl/workbook.xml')
  if (!wbXml) return out
  for (const m of wbXml.matchAll(/<definedName\b([^>]*)>([\s\S]*?)<\/definedName>/g)) {
    const name = /name="([^"]+)"/.exec(m[1])?.[1]
    if (!name || /^_xl(nm|fn|ws)\./i.test(name) || /hidden="(1|true)"/.test(m[1])) continue
    const ref = stripXlfn(unxml(m[2]).trim())
    if (!ref || /#REF!/.test(ref) || /\[\d+\]/.test(ref)) continue // битые и внешние ссылки
    if (!out.names.some(n => n.name.toUpperCase() === unxml(name).toUpperCase())) out.names.push({name: unxml(name), ref})
  }
  const wbRels = parseRels((await read('xl/_rels/workbook.xml.rels')) || '')
  let charts = 0
  for (const m of wbXml.matchAll(/<sheet\b([^>]*)\/?>/g)) {
    const name = unxml(/name="([^"]*)"/.exec(m[1])?.[1] || '')
    const rid = /r:id="([^"]+)"/.exec(m[1])?.[1] || ''
    const rel = wbRels.get(rid)
    if (!rel) continue
    const path = resolvePath('xl/workbook.xml', rel.target)
    const extras: SheetExtras = {validations: [], charts: [], filters: new Map(), negativeBars: new Map(), sparklines: [], pivots: []}
    out.sheets.set(name.toLowerCase(), extras)
    const xml = await read(path)
    if (!xml) continue
    extras.validations = parseValidationsXml(xml)
    extras.sparklines = parseSparklines(xml, name)
    for (const m of xml.matchAll(/<x14:conditionalFormatting\b[\s\S]*?<\/x14:conditionalFormatting>/g)) {
      const neg = /<x14:negativeFillColor\b[^>]*rgb="[0-9A-Fa-f]{2}([0-9A-Fa-f]{6})"/.exec(m[0])
      const ref = /<xm:sqref>([^<]+)<\/xm:sqref>/.exec(m[0])
      if (neg && ref && /type="dataBar"/.test(m[0])) extras.negativeBars.set(ref[1].trim(), '#' + neg[1].toUpperCase())
    }
    const af = /<autoFilter\b[^>]*>([\s\S]*?)<\/autoFilter>/.exec(xml)
    if (af) {
      for (const fc of af[1].matchAll(/<filterColumn colId="(\d+)"[^>]*>([\s\S]*?)<\/filterColumn>/g)) {
        const f = parseFilterColumn(fc[2], (id, kind) => dxfColors[id]?.[kind])
        if (f) extras.filters.set(+fc[1], f)
      }
    }
    const dir = path.slice(0, path.lastIndexOf('/'))
    const sheetRels = parseRels((await read(`${dir}/_rels/${path.slice(path.lastIndexOf('/') + 1)}.rels`)) || '')
    // сводные таблицы листа
    for (const rel of sheetRels.values()) {
      if (!/\/pivotTable$/.test(rel.type)) continue
      try {
        const tPath = resolvePath(path, rel.target)
        const tXml = await read(tPath)
        if (!tXml) continue
        const tRels = parseRels((await read(`${tPath.slice(0, tPath.lastIndexOf('/'))}/_rels/${tPath.slice(tPath.lastIndexOf('/') + 1)}.rels`)) || '')
        const cRel = [...tRels.values()].find(r => /\/pivotCacheDefinition$/.test(r.type))
        const cXml = cRel ? await read(resolvePath(tPath, cRel.target)) : undefined
        const pv = cXml ? parsePivot(tXml, cXml, `pvt${out.sheets.size}x${extras.pivots.length}`) : null
        if (pv) extras.pivots.push(pv)
      } catch {
        // повреждённая сводная — останутся значения
      }
    }
    const drawingRid = /<drawing r:id="([^"]+)"/.exec(xml)?.[1]
    if (!drawingRid) continue
    const drel = sheetRels.get(drawingRid)
    if (!drel) continue
    const drawingPath = resolvePath(path, drel.target)
    const drawing = await read(drawingPath)
    if (!drawing) continue
    const ddir = drawingPath.slice(0, drawingPath.lastIndexOf('/'))
    const drels = parseRels((await read(`${ddir}/_rels/${drawingPath.slice(drawingPath.lastIndexOf('/') + 1)}.rels`)) || '')
    for (const anchor of parseDrawingXml(drawing)) {
      const crel = drels.get(anchor.rid)
      if (!crel) continue
      const chartText = await read(resolvePath(drawingPath, crel.target))
      const parsed = chartText ? parseChartXml(chartText) : null
      if (parsed) {
        extras.charts.push({...parsed, ...anchor})
        charts++
      }
    }
  }
  if (charts) warnings.push({key: 'import.charts', params: {count: charts}})
  return out
}

/** Снимает служебные префиксы новых функций: _xlfn.XLOOKUP -> XLOOKUP. */
export function stripXlfn(formula: string): string {
  return formula.replace(/_xl(?:fn|ws|pm)\./gi, '')
      // ANCHORARRAY(D1) -> D1#, SINGLE(x) -> @x — как их показывает Excel
      .replace(/(?<![\w.])ANCHORARRAY\(((?:'(?:[^']|'')+'!|[^()!,;\s"]+!)?\$?[A-Za-z]{1,3}\$?\d+)\)/gi, '$1#')
      .replace(/(?<![\w.])SINGLE\((\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)\)/gi, '@$1')
      .replace(/(?<![\w.])SINGLE\(/gi, '@(')
}

// ---------------- функции Excel из ExcelJS: проверка, правила, примечания ----------------

const OPS = new Set<CompareOperator>(['between', 'notBetween', 'equal', 'notEqual', 'greaterThan',
  'lessThan', 'greaterThanOrEqual', 'lessThanOrEqual'])

/** Прямоугольники из набора ячеек (жадно: вниз, потом вправо). */
export function cellsToRanges(cells: Array<[number, number]>): CellRange[] {
  const set = new Set(cells.map(([r, c]) => `${r}:${c}`))
  const sorted = [...cells].sort((a, b) => a[1] - b[1] || a[0] - b[0])
  const out: CellRange[] = []
  for (const [r, c] of sorted) {
    if (!set.has(`${r}:${c}`)) continue
    let r2 = r
    while (set.has(`${r2 + 1}:${c}`)) r2++
    let c2 = c
    const colFull = (cc: number) => {
      for (let i = r; i <= r2; i++) if (!set.has(`${i}:${cc}`)) return false
      return true
    }
    while (colFull(c2 + 1)) c2++
    for (let i = r; i <= r2; i++) for (let j = c; j <= c2; j++) set.delete(`${i}:${j}`)
    out.push({r1: r, c1: c, r2, c2})
  }
  return out
}

/** Операнд из файла -> наш текст: формула получает '=', текст в кавычках — без них. */
function operandIn(v: unknown): string {
  if (v instanceof Date) return serialToDateText((v.getTime() - EPOCH) / DAY)
  if (typeof v === 'number') return numberToRaw(v)
  const t = String(v ?? '').trim()
  if (/^"[\s\S]*"$/.test(t)) return t.slice(1, -1).replace(/""/g, '"')
  if (t === '' || parseNumberLike(t)) return t
  return '=' + stripXlfn(t)
}

function parseNumberLike(t: string): boolean {
  return /^-?\d+(\.\d+)?(e[-+]?\d+)?$/i.test(t)
}

const DV_TYPES = new Set(['list', 'whole', 'decimal', 'date', 'time', 'textLength', 'custom'])

/** <dataValidation> (и x14-вариант из extLst — для списков с других листов). */
export function parseValidationsXml(xml: string): DataValidation[] {
  const out: DataValidation[] = []
  const attr = (a: string, n: string) => {
    const m = new RegExp(`\\b${n}="([^"]*)"`).exec(a)
    return m ? unxml(m[1]) : undefined
  }
  const blocks = [...xml.matchAll(/<(x14:)?dataValidation\b([^>]*)>([\s\S]*?)<\/\1?dataValidation>/g)]
  for (const b of blocks) {
    const a = b[2]
    const inner = b[3]
    const type = attr(a, 'type') || 'any'
    if (!DV_TYPES.has(type)) continue
    const formula = (n: number) => {
      const m = new RegExp(`<(?:x14:)?formula${n}>\\s*(?:<xm:f>)?([\\s\\S]*?)(?:</xm:f>)?\\s*</(?:x14:)?formula${n}>`).exec(inner)
      return m ? unxml(m[1]).trim() : undefined
    }
    const sqref = attr(a, 'sqref') || /<xm:sqref>([\s\S]*?)<\/xm:sqref>/.exec(inner)?.[1] || ''
    const f1 = formula(1)
    if (f1 === undefined) continue
    const f2 = formula(2)
    const value = (f: string): string => {
      if (/^"[\s\S]*"$/.test(f)) return f.slice(1, -1).replace(/""/g, '"')
      if (/^-?\d+(\.\d+)?(e[-+]?\d+)?$/i.test(f)) {
        return type === 'date' ? serialToDateText(+f) : numberToRaw(+f)
      }
      return '=' + stripXlfn(f)
    }
    const rule: Omit<DataValidation, 'id' | 'range'> = {
      type: type as DataValidation['type'],
      formula1: type === 'list' && /^"/.test(f1) ? f1.slice(1, -1).replace(/""/g, '"') : value(f1)
    }
    if (type === 'custom' && !rule.formula1.startsWith('=')) rule.formula1 = '=' + rule.formula1
    if (type !== 'list' && type !== 'custom') {
      const op = attr(a, 'operator') as CompareOperator | undefined
      rule.operator = op && OPS.has(op) ? op : 'between'
      if (f2 !== undefined) rule.formula2 = value(f2)
    }
    rule.allowBlank = /^(1|true)$/.test(attr(a, 'allowBlank') || '')
    const style = attr(a, 'errorStyle')
    if (style === 'warning' || style === 'information') rule.errorStyle = style
    for (const k of ['errorTitle', 'error', 'promptTitle', 'prompt'] as const) {
      const v = attr(a, k)
      if (v) rule[k] = v
    }
    for (const part of sqref.trim().split(/\s+/)) {
      const g = decodeRef(part)
      if (!g || g.r1 >= MAX_ROWS || g.c1 >= MAX_COLS) continue
      out.push({...rule, id: `dv${out.length}`, range: {...g, r2: Math.min(g.r2, MAX_ROWS - 1), c2: Math.min(g.c2, MAX_COLS - 1)}})
    }
  }
  return out
}

function cfStyleIn(style: any, theme: string[]): CFStyle {
  const out: CFStyle = {}
  const font = style?.font
  if (font) {
    const color = resolveColor(font.color as XlsxColor | undefined, theme)
    if (color) out.color = color
    if (font.bold) out.fontWeight = 'bold'
    if (font.italic) out.fontStyle = 'italic'
    const deco = [font.underline ? 'underline' : '', font.strike ? 'line-through' : ''].filter(Boolean).join(' ')
    if (deco) out.textDecoration = deco
  }
  const fill = style?.fill
  if (fill) {
    const bg = resolveColor((fill.bgColor || fill.fgColor) as XlsxColor | undefined, theme)
    if (bg) out.backgroundColor = bg
  }
  return out
}

function cfRuleIn(rule: any, theme: string[]): CFRule | null {
  const style = cfStyleIn(rule.style, theme)
  const f = (rule.formulae || []) as unknown[]
  switch (rule.type) {
    case 'cellIs':
      if (!OPS.has(rule.operator) || f[0] === undefined) return null
      return {
        type: 'cellIs', operator: rule.operator, formula1: operandIn(f[0]),
        ...(f[1] !== undefined ? {formula2: operandIn(f[1])} : {}), style
      }
    case 'containsText':
    case 'notContainsText':
    case 'beginsWith':
    case 'endsWith': {
      const op = rule.operator === 'notContains' || rule.type === 'notContainsText' ? 'notContains'
        : rule.type === 'beginsWith' || rule.operator === 'beginsWith' ? 'beginsWith'
          : rule.type === 'endsWith' || rule.operator === 'endsWith' ? 'endsWith' : 'containsText'
      if (rule.text === undefined) return null
      return {type: 'containsText', operator: op, text: String(rule.text), style}
    }
    case 'top10':
      return {type: 'top10', rank: rule.rank || 10, percent: !!rule.percent, bottom: !!rule.bottom, style}
    case 'aboveAverage':
      return {type: 'aboveAverage', below: rule.aboveAverage === false, style}
    case 'duplicateValues':
    case 'uniqueValues':
      return {type: 'duplicateValues', unique: rule.type === 'uniqueValues', style}
    case 'containsBlanks':
    case 'notContainsBlanks':
      return {type: 'blanks', not: rule.type === 'notContainsBlanks', style}
    case 'expression':
      return f[0] === undefined ? null : {type: 'expression', formula: '=' + stripXlfn(String(f[0])), style}
    case 'colorScale': {
      const colors = ((rule.color || []) as XlsxColor[]).map(c => resolveColor(c, theme) || '#FFFFFF')
      return colors.length >= 2 ? {type: 'colorScale', colors: colors.slice(0, 3)} : null
    }
    case 'dataBar': {
      const color = resolveColor(rule.color as XlsxColor | undefined, theme)
      return {type: 'dataBar', color: color || '#638EC6'}
    }
    case 'iconSet': {
      // наборы Excel 2010 (треугольники, звёзды, квадраты) — на похожие наши
      const ext: Record<string, IconSetName> = {'3Triangles': '3Arrows', '3Stars': '3Signs', '5Boxes': '5Quarters', '4RedToBlack': '4TrafficLights'}
      const name = String(rule.iconSet || '3TrafficLights1')
      const set: IconSetName = isIconSet(name) ? name : ext[name] || '3TrafficLights1'
      const cfvo = ((rule.cfvo || []) as Array<{type?: string; value?: unknown}>).slice(1)
      const types = new Set(cfvo.map(c => c.type))
      const kind = types.size === 1 ? ({percent: 'percent', percentile: 'percentile', num: 'number'} as const)[[...types][0] as 'percent'] : undefined
      const thresholds = cfvo.map(c => Number(c.value))
      const ok = kind && thresholds.length === ICON_SETS[set].length - 1 && thresholds.every(Number.isFinite)
      return {
        type: 'iconSet', set,
        ...(ok ? {thresholds, kind} : {}),
        ...(rule.reverse ? {reverse: true} : {}),
        ...(rule.showValue === false || rule.showValue === 0 || rule.showValue === '0' ? {showValue: false} : {})
      }
    }
    default:
      return null
  }
}

/** x14:sparklineGroup -> наши группы (места и данные — охватывающие диапазоны). */
export function parseSparklines(xml: string, sheetName: string): SparklineGroup[] {
  const out: SparklineGroup[] = []
  const rgb = (body: string, tag: string) => {
    const m = new RegExp(`<x14:${tag}\\b[^>]*rgb="[0-9A-Fa-f]{2}([0-9A-Fa-f]{6})"`).exec(body)
    return m ? '#' + m[1].toUpperCase() : undefined
  }
  let n = 0
  for (const m of xml.matchAll(/<x14:sparklineGroup\b([^>]*)>([\s\S]*?)<\/x14:sparklineGroup>/g)) {
    const attrs = m[1]
    const body = m[2]
    const type = /type="column"/.test(attrs) ? 'column' : /type="stacked"/.test(attrs) ? 'winloss' : 'line'
    let loc: CellRange | null = null
    let src: CellRange | null = null
    let srcSheet: string | undefined
    const grow = (a: CellRange | null, b: CellRange): CellRange => (a
      ? {r1: Math.min(a.r1, b.r1), c1: Math.min(a.c1, b.c1), r2: Math.max(a.r2, b.r2), c2: Math.max(a.c2, b.c2)}
      : b)
    for (const sp of body.matchAll(/<x14:sparkline>([\s\S]*?)<\/x14:sparkline>/g)) {
      const f = /<xm:f>([^<]*)<\/xm:f>/.exec(sp[1])?.[1]
      const sq = /<xm:sqref>([^<]*)<\/xm:sqref>/.exec(sp[1])?.[1]
      const ref = f ? parseSheetRange(unxml(f)) : null
      const at = sq ? decodeRef(sq.trim()) : null
      if (!ref || !at) continue
      srcSheet = ref.sheet
      src = grow(src, ref.range)
      loc = grow(loc, at)
    }
    if (!loc || !src) continue
    const sameSheet = !srcSheet || srcSheet.toLowerCase() === sheetName.toLowerCase()
    out.push({
      id: `spk${n++}`, type, location: loc,
      source: sameSheet ? {range: src} : {sheet: srcSheet, range: src},
      color: rgb(body, 'colorSeries') || '#376092',
      negativeColor: rgb(body, 'colorNegative') || '#D00000',
      ...(/markers="(1|true)"/.test(attrs) ? {markers: true} : {}),
      ...(/high="(1|true)"/.test(attrs) || /low="(1|true)"/.test(attrs) ? {highLow: true} : {})
    })
  }
  return out
}

function condFormatsFrom(ws: AnyWs, theme: string[], negativeBars?: Map<string, string>): SheetState['condFormats'] {
  const list: Array<{priority: number; range: CellRange; rule: CFRule}> = []
  for (const cf of (ws.conditionalFormattings || []) as any[]) {
    const ranges = String(cf.ref || '').split(/\s+/).map(decodeRef).filter((g): g is CellRange => !!g)
    for (const rule of cf.rules || []) {
      let ours = cfRuleIn(rule, theme)
      if (!ours) continue
      const neg = negativeBars?.get(String(cf.ref || '').trim())
      if (ours.type === 'dataBar' && neg) ours = {...ours, negativeColor: neg}
      for (const range of ranges) {
        list.push({priority: rule.priority ?? 999, range: {...range, r2: Math.min(range.r2, MAX_ROWS - 1), c2: Math.min(range.c2, MAX_COLS - 1)}, rule: ours})
      }
    }
  }
  return list.sort((a, b) => a.priority - b.priority)
      .map((x, i) => ({id: `cf${i}`, range: x.range, rule: x.rule}))
}

function noteText(note: unknown): string {
  if (!note) return ''
  if (typeof note === 'string') return note
  const texts = (note as {texts?: Array<{text: string}>}).texts
  return Array.isArray(texts) ? texts.map(t => t.text).join('') : ''
}

function colLetters(n: number): string {
  let s = ''
  for (let x = n; x > 0; x = Math.floor((x - 1) / 26)) s = String.fromCharCode(65 + ((x - 1) % 26)) + s
  return s
}

function sheetFromExcelJS(
    ws: AnyWs,
    theme: string[],
    def: DefaultFont,
    sheetIndex: number,
    sheetNames: Set<string>,
    pending: Pending[],
    unknown: Set<string>,
    warnings: ImportWarning[],
    extras?: SheetExtras
): SheetState {
  const sheet = emptySheet(ws.name)
  const defColChars = ws.properties?.defaultColWidth ?? 8.43
  const defRowPt = ws.properties?.defaultRowHeight ?? 15
  sheet.defaultColWidth = Math.round(defColChars * 7 + 5)
  sheet.defaultRowHeight = Math.max(18, Math.round(defRowPt * 4 / 3))
  let maxRow = -1
  let maxCol = -1
  let truncated = false
  let cells = 0

  const cols: any[] = ws.columns || []
  cols.forEach((col: any, c: number) => {
    if (!col || c >= MAX_COLS) return
    if (col.hidden) {
      sheet.hiddenCols = {...sheet.hiddenCols, [c]: true}
    } else if (col.width) {
      const px = Math.round(col.width * 7 + 5)
      if (Math.abs(px - sheet.defaultColWidth!) > 1) sheet.colState[c] = Math.min(px, 1000)
    }
  })
  const arrays: CellRange[] = []

  ws.eachRow({includeEmpty: true}, (row: any, rowNumber: number) => {
    const r = rowNumber - 1
    if (r >= MAX_ROWS || cells >= MAX_CELLS) {
      truncated = true
      return
    }
    if (row.hidden) {
      ;(sheet.hiddenRows ||= {})[r] = true
    } else if (row.height) {
      const px = Math.round(row.height * 4 / 3)
      if (Math.abs(px - sheet.defaultRowHeight!) > 1) sheet.rowState[r] = Math.min(px, 600)
    }
    row.eachCell({includeEmpty: true}, (cell: AnyCell, colNumber: number) => {
      const c = colNumber - 1
      if (c >= MAX_COLS) {
        truncated = true
        return
      }
      const id = `${r}:${c}`
      const style = fromExcelStyle(cell.style as XStyle, theme, def)
      if (style) {
        sheet.stylesState[id] = style
        maxRow = Math.max(maxRow, r)
        maxCol = Math.max(maxCol, c)
      }
      // скрытые ячейки объединения отдают значение главной — пропускаем
      if (cell.type === 1) return
      const note = noteText(cell.note)
      if (note) (sheet.comments ||= {})[id] = note
      const v = cell.value
      let raw = ''
      if (v === null || v === undefined) {
        raw = ''
      } else if (typeof v === 'number') {
        raw = numberToRaw(v)
      } else if (typeof v === 'string') {
        raw = textToRaw(v)
      } else if (typeof v === 'boolean') {
        raw = v ? 'TRUE' : 'FALSE'
      } else if (v instanceof Date) {
        const serial = (v.getTime() - EPOCH) / DAY
        raw = serialToDateText(serial)
        if (!style?.numFmt) {
          sheet.stylesState[id] = {...sheet.stylesState[id], numFmt: serial < 1 ? 'hh:mm:ss' : 'dd.mm.yyyy'}
        }
      } else if (typeof v === 'object') {
        if ('formula' in v || 'sharedFormula' in v) {
          let formula: string | undefined = v.formula ? stripXlfn(v.formula) : undefined
          if (!formula && v.sharedFormula) {
            const master = ws.getCell(v.sharedFormula)
            const mf = master?.value?.formula
            if (mf) {
              const dr = cell.row - master.row
              const dc = cell.col - master.col
              formula = translateFormula('=' + stripXlfn(mf), dr, dc).slice(1)
            }
          }
          const res = resultValue(v.result)
          let live = false
          if (formula) {
            try {
              live = supportedFormula(parseFormula(formula), sheetNames, unknown)
            } catch {
              live = false
            }
          }
          const isArray = v.shareType === 'array'
          if (isArray && v.ref) {
            const g = decodeRef(String(v.ref))
            if (g && (g.r1 !== g.r2 || g.c1 !== g.c2)) arrays.push(g)
          }
          if (live && formula) {
            raw = '=' + formula
            if (v.result !== undefined) {
              pending.push({sheet: sheetIndex, id, cached: res.value, cachedRaw: res.raw, legacy: !isArray})
            }
          } else {
            raw = res.raw
          }
        } else if ('richText' in v) {
          raw = textToRaw(richText(v))
        } else if ('hyperlink' in v) {
          const t = typeof v.text === 'string' ? v.text : richText(v.text || {})
          raw = textToRaw(t || String(v.hyperlink))
        } else if ('error' in v) {
          raw = String(v.error)
        }
      }
      if (raw === '') return
      sheet.dataState[id] = raw
      cells++
      maxRow = Math.max(maxRow, r)
      maxCol = Math.max(maxCol, c)
    })
  })

  for (const ref of (ws.model?.merges || []) as string[]) {
    const m = decodeRef(ref)
    if (!m || m.r1 >= MAX_ROWS || m.c1 >= MAX_COLS) continue
    const merge = {...m, r2: Math.min(m.r2, MAX_ROWS - 1), c2: Math.min(m.c2, MAX_COLS - 1)}
    if (merge.r1 === merge.r2 && merge.c1 === merge.c2) continue
    sheet.merges.push(merge)
    for (let r = merge.r1; r <= merge.r2; r++) {
      for (let c = merge.c1; c <= merge.c2; c++) {
        if (r !== merge.r1 || c !== merge.c1) delete sheet.dataState[`${r}:${c}`]
      }
    }
    maxRow = Math.max(maxRow, merge.r2)
    maxCol = Math.max(maxCol, merge.c2)
  }

  // массивные формулы: значения в области разлива — кэш Excel, их пересчитает наш движок
  for (const g of arrays) {
    const live = (sheet.dataState[`${g.r1}:${g.c1}`] || '').startsWith('=')
    if (!live) continue
    for (let r = g.r1; r <= g.r2; r++) {
      for (let c = g.c1; c <= g.c2; c++) {
        if (r !== g.r1 || c !== g.c1) delete sheet.dataState[`${r}:${c}`]
      }
    }
  }
  if (extras?.validations.length) sheet.validations = extras.validations
  const condFormats = condFormatsFrom(ws, theme, extras?.negativeBars)
  if (condFormats?.length) sheet.condFormats = condFormats
  const af = ws.autoFilter
  if (af) {
    const g = typeof af === 'string'
      ? decodeRef(af)
      : af.from && af.to
        ? decodeRef(`${typeof af.from === 'string' ? af.from : colLetters(af.from.column) + af.from.row}:${typeof af.to === 'string' ? af.to : colLetters(af.to.column) + af.to.row}`)
        : null
    if (g) {
      const columns: Record<string, ColumnFilter> = {}
      for (const [colId, f] of extras?.filters || []) columns[g.c1 + colId] = f
      sheet.autoFilter = {range: g, columns}
    }
  }
  if (extras?.sparklines.length) sheet.sparklines = extras.sparklines
  if (extras?.pivots.length) sheet.pivots = extras.pivots
  if (extras?.charts.length) {
    const colPx = (i: number) => (sheet.hiddenCols?.[i] ? 0 : sheet.colState[i] ?? sheet.defaultColWidth!)
    const rowPx = (i: number) => (sheet.hiddenRows?.[i] ? 0 : sheet.rowState[i] ?? sheet.defaultRowHeight!)
    let n = 0
    for (const ch of extras.charts) {
      const ranges = ch.refs.map(parseSheetRange)
          .filter((x): x is NonNullable<typeof x> => !!x && x.sheet.toLowerCase() === ws.name.toLowerCase())
          .map(x => x.range)
      if (!ranges.length) continue
      const range = ranges.reduce((a, b) => ({
        r1: Math.min(a.r1, b.r1), c1: Math.min(a.c1, b.c1), r2: Math.max(a.r2, b.r2), c2: Math.max(a.c2, b.c2)
      }))
      let x = 46 + ch.colOff
      for (let i = 0; i < ch.col; i++) x += colPx(i)
      let y = 22 + ch.rowOff
      for (let i = 0; i < ch.row; i++) y += rowPx(i)
      const chart: ChartObject = {id: `cht${sheetIndex}x${n++}`, type: ch.type, title: ch.title, range, x: Math.round(x), y: Math.round(y)}
      if (ch.secondary?.length) chart.secondary = ch.secondary
      if (ch.stack) chart.stack = ch.stack
      sheet.charts.push(chart)
    }
  }

  const view = (ws.views || [])[0]
  if (view && view.state === 'frozen' && (view.xSplit || view.ySplit)) {
    sheet.freeze = {rows: view.ySplit || 0, cols: view.xSplit || 0}
  }
  if (truncated) {
    warnings.push({key: 'import.truncated', params: {sheet: ws.name, rows: MAX_ROWS, cols: MAX_COLS}})
  }
  sheet.rowsCount = Math.max(maxRow + 2, defaultRows)
  sheet.colsCount = Math.max(maxCol + 2, defaultCols)
  return sheet
}

async function parseWithExcelJS(
    buffer: ArrayBuffer, warnings: ImportWarning[]
): Promise<{sheets: SheetState[]; names: NamedRange[]}> {
  const ExcelJS = await loadExcelJS()
  const wb = new ExcelJS.Workbook()
  await wb.xlsx.load(buffer)
  const anyWb = wb as any
  const theme = parseThemeColors(anyWb._themes?.theme1)
  const extras = await readZipExtras(buffer, warnings)
  const def = extras.font
  knownNames = new Set(extras.names.map(n => n.name.toUpperCase()))
  const worksheets: AnyWs[] = anyWb.worksheets.filter((ws: AnyWs) => ws.state !== 'veryHidden')
  const names = new Set<string>(worksheets.map((ws: AnyWs) => String(ws.name).toLowerCase()))
  const pending: Pending[] = []
  const unknown = new Set<string>()
  const sheets = worksheets.map((ws: AnyWs, i: number) =>
    sheetFromExcelJS(ws, theme, def, i, names, pending, unknown, warnings, extras.sheets.get(String(ws.name).toLowerCase())))
  // имена, ссылающиеся на неизвестные листы, бесполезны
  const bookNames = extras.names.filter(n => {
    try {
      return supportedFormula(parseFormula(n.ref), names, new Set())
    } catch {
      return false
    }
  })
  knownNames = new Set()
  const replaced = verifyFormulas(sheets, pending, bookNames)
  if (unknown.size) {
    warnings.push({key: 'import.unknownFunctions', params: {list: [...unknown].slice(0, 12).join(', ')}})
  }
  if (replaced) {
    warnings.push({key: 'import.formulasReplaced', params: {count: replaced}})
  }
  return {sheets, names: bookNames}
}
/* eslint-enable @typescript-eslint/no-explicit-any */

// ---------------- SheetJS (.xls, .ods и запасной путь) ----------------

function legacyCellRaw(cell: {t: string; v?: unknown; z?: unknown; w?: string}, XLSX: XlsxLib): {raw: string; numFmt?: string} {
  const fmt = typeof cell.z === 'string' && !/^general$/i.test(cell.z) ? cell.z : undefined
  switch (cell.t) {
    case 'n': {
      const v = cell.v as number
      if (fmt && XLSX.SSF.is_date(fmt)) return {raw: serialToDateText(v), numFmt: fmt}
      return {raw: numberToRaw(v), numFmt: fmt}
    }
    case 'b':
      return {raw: cell.v ? 'TRUE' : 'FALSE'}
    case 'e':
      return {raw: cell.w || '#N/A'}
    case 'd': {
      const d = cell.v as Date
      return {raw: serialToDateText((d.getTime() - EPOCH) / DAY), numFmt: fmt || 'dd.mm.yyyy'}
    }
    default:
      return {raw: cell.v == null ? '' : textToRaw(String(cell.v)), numFmt: fmt}
  }
}

async function parseWithSheetJS(buffer: ArrayBuffer, warnings: ImportWarning[]): Promise<SheetState[]> {
  const XLSX = await loadXlsx()
  const wb = XLSX.read(buffer, {type: 'array', cellFormula: true, cellNF: true, cellStyles: true})
  const names = new Set(wb.SheetNames.map(n => n.toLowerCase()))
  const pending: Pending[] = []
  const unknown = new Set<string>()
  const sheets = wb.SheetNames.map((name, sheetIndex) => {
    const ws = wb.Sheets[name]
    const sheet = emptySheet(name)
    const ref = ws['!ref']
    if (!ref) return sheet
    const range = XLSX.utils.decode_range(ref)
    let maxRow = -1
    let maxCol = -1
    for (let r = range.s.r; r <= Math.min(range.e.r, MAX_ROWS - 1); r++) {
      for (let c = range.s.c; c <= Math.min(range.e.c, MAX_COLS - 1); c++) {
        // eslint-disable-next-line @typescript-eslint/no-explicit-any
        const cell = ws[XLSX.utils.encode_cell({r, c})] as any
        if (!cell) continue
        const id = `${r}:${c}`
        const {raw, numFmt} = legacyCellRaw(cell, XLSX)
        const style: CellStyles = {}
        const fill = cell.s as {patternType?: string; fgColor?: {rgb?: string}} | undefined
        const rgb = fill?.patternType === 'solid' ? fill.fgColor?.rgb : undefined
        if (rgb && /^[0-9a-f]{6,8}$/i.test(rgb) && !/FFFFFF$/i.test(rgb)) {
          style.backgroundColor = '#' + rgb.slice(-6).toUpperCase()
        }
        if (numFmt) style.numFmt = numFmt
        if (Object.keys(style).length) sheet.stylesState[id] = style
        let value = raw
        if (cell.f) {
          const f = stripXlfn(String(cell.f))
          try {
            if (supportedFormula(parseFormula(f), names, unknown)) {
              value = '=' + f
              pending.push({sheet: sheetIndex, id, cached: rawToValue(raw), cachedRaw: raw})
            }
          } catch {
            // формула не разобралась — остаётся значение
          }
        }
        if (value === '') continue
        sheet.dataState[id] = value
        maxRow = Math.max(maxRow, r)
        maxCol = Math.max(maxCol, c)
      }
    }
    ;(ws['!cols'] || []).forEach((col, c) => {
      if (col && !col.hidden && c < MAX_COLS) {
        const px = col.wpx ?? (col.wch ? Math.round(col.wch * 7 + 5) : 0)
        if (px > 10) sheet.colState[c] = Math.min(px, 1000)
      }
    })
    ;(ws['!rows'] || []).forEach((row, r) => {
      if (row && !row.hidden && r < MAX_ROWS) {
        const px = row.hpx ?? (row.hpt ? Math.round(row.hpt * 4 / 3) : 0)
        if (px > 10) sheet.rowState[r] = Math.min(Math.round(px), 600)
      }
    })
    for (const m of ws['!merges'] || []) {
      if (m.s.r >= MAX_ROWS || m.s.c >= MAX_COLS) continue
      const merge = {r1: m.s.r, c1: m.s.c, r2: Math.min(m.e.r, MAX_ROWS - 1), c2: Math.min(m.e.c, MAX_COLS - 1)}
      if (merge.r1 === merge.r2 && merge.c1 === merge.c2) continue
      sheet.merges.push(merge)
      maxRow = Math.max(maxRow, merge.r2)
      maxCol = Math.max(maxCol, merge.c2)
    }
    if (range.e.r >= MAX_ROWS || range.e.c >= MAX_COLS) {
      warnings.push({key: 'import.truncated', params: {sheet: name, rows: MAX_ROWS, cols: MAX_COLS}})
    }
    sheet.rowsCount = Math.max(maxRow + 2, defaultRows)
    sheet.colsCount = Math.max(maxCol + 2, defaultCols)
    return sheet
  })
  const replaced = verifyFormulas(sheets, pending)
  if (unknown.size) {
    warnings.push({key: 'import.unknownFunctions', params: {list: [...unknown].slice(0, 12).join(', ')}})
  }
  if (replaced) warnings.push({key: 'import.formulasReplaced', params: {count: replaced}})
  return sheets
}

// ---------------- CSV ----------------

function sheetFromCsv(name: string, rows: string[][], warnings: ImportWarning[]): SheetState {
  const sheet = emptySheet(name)
  let maxCol = -1
  rows.slice(0, MAX_ROWS).forEach((line, r) => {
    line.slice(0, MAX_COLS).forEach((value, c) => {
      if (value !== '') {
        // "=1+1" из CSV — это текст, а не формула (защита от CSV-инъекций)
        sheet.dataState[`${r}:${c}`] = value.startsWith('=') ? "'" + value : value
        maxCol = Math.max(maxCol, c)
      }
    })
  })
  if (rows.length > MAX_ROWS) {
    warnings.push({key: 'import.csvTruncated', params: {rows: MAX_ROWS}})
  }
  sheet.rowsCount = Math.max(Math.min(rows.length, MAX_ROWS) + 1, defaultRows)
  sheet.colsCount = Math.max(maxCol + 2, defaultCols)
  return sheet
}

/**
 * Парсит .xlsx/.xlsm/.xls/.ods/.csv в документ: каждый лист файла -> вкладка.
 * Сетка переносится 1:1 (A1 файла = A1 таблицы).
 */
export async function parseSpreadsheetFile(file: File): Promise<ImportResult> {
  const buffer = await file.arrayBuffer()
  const warnings: ImportWarning[] = []
  const title = file.name.replace(/\.[^.]+$/, '') || 'Import'

  if (/\.(csv|tsv|txt)$/i.test(file.name)) {
    const rows = parseCsv(decodeText(buffer))
    return {title, sheets: [sheetFromCsv(title.slice(0, 31), rows, warnings)], warnings}
  }

  let sheets: SheetState[]
  let names: NamedRange[] = []
  const isZip = new Uint8Array(buffer.slice(0, 2))[0] === 0x50 // 'PK' — OOXML
  if (isZip && !/\.ods$/i.test(file.name)) {
    try {
      ;({sheets, names} = await parseWithExcelJS(buffer, warnings))
    } catch (e) {
      knownNames = new Set()
      // нестандартный/strict OOXML — пробуем SheetJS
      warnings.length = 0
      sheets = await parseWithSheetJS(buffer, warnings)
    }
  } else {
    sheets = await parseWithSheetJS(buffer, warnings)
  }
  return {title, sheets: sheets.length ? sheets : [emptySheet()], warnings, ...(names.length ? {names} : {})}
}

/** Совместимое имя. */
export const parseXlsxFile = parseSpreadsheetFile
