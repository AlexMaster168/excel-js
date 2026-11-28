// Импорт .xlsx (ExcelJS: значения, формулы, стили, форматы, объединения, размеры,
// закрепление областей), .xls/.ods (SheetJS) и .csv (свой парсер).

import {emptySheet} from '@/redux/initialState'
import {defaultCols, defaultRows} from '@/constants'
import type {CellRange, CellStyles, SheetState} from '@/redux/types'
import {createEvaluator} from '@core/formula/evaluator'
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
import {parseThemeColors} from '@core/xlsx/theme'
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

/** Формулу можно оставить живой: все функции и листы известны. */
function supportedFormula(node: Node, sheetNames: Set<string>, unknown: Set<string>): boolean {
  switch (node.k) {
    case 'call': {
      let ok = !!FUNCTIONS[node.name]
      if (!ok) unknown.add(node.name)
      for (const a of node.args) ok = supportedFormula(a, sheetNames, unknown) && ok
      return ok
    }
    case 'name':
      unknown.add(node.name)
      return false
    case 'ref':
    case 'range':
      return node.sheet === undefined || sheetNames.has(node.sheet.toLowerCase())
    case 'un':
    case 'pct':
      return supportedFormula(node.a, sheetNames, unknown)
    case 'bin':
      return supportedFormula(node.a, sheetNames, unknown) && supportedFormula(node.b, sheetNames, unknown)
    case 'array':
      return node.rows.every(r => r.every(n => supportedFormula(n, sheetNames, unknown)))
    default:
      return true
  }
}

const VOLATILE = /\b(TODAY|NOW|RAND|RANDBETWEEN|OFFSET|INDIRECT)\s*\(/i

function sameValue(ours: CellValue, theirs: CellValue): boolean {
  if (theirs instanceof FormulaError || ours instanceof FormulaError) {
    return theirs instanceof FormulaError && ours instanceof FormulaError && theirs.code === ours.code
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
}

/**
 * Формулы, которые наш движок считает иначе, чем Excel, заменяем значением из файла —
 * лучше верные данные, чем «живая» неверная формула.
 */
function verifyFormulas(sheets: SheetState[], pending: Pending[]): number {
  let replaced = 0
  const left = pending.filter(p => !VOLATILE.test(sheets[p.sheet].dataState[p.id] || ''))
  for (let pass = 0; pass < 4 && left.length; pass++) {
    const ev = createEvaluator(sheets)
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

/** Шрифт по умолчанию книги — первый шрифт в xl/styles.xml (стиль «Обычный»). */
async function detectDefaultFont(buffer: ArrayBuffer): Promise<DefaultFont> {
  const fallback = {name: 'Calibri', size: 11}
  try {
    const JSZip = (await import('jszip')).default
    const zip = await JSZip.loadAsync(buffer)
    const xml = await zip.file('xl/styles.xml')?.async('string')
    const font = xml && /<fonts[^>]*>\s*<font\b[^>]*>([\s\S]*?)<\/font>/.exec(xml)
    if (!font) return fallback
    const size = /<sz val="([\d.]+)"/.exec(font[1])
    const name = /<name val="([^"]+)"/.exec(font[1])
    return {name: name ? name[1] : fallback.name, size: size ? Number(size[1]) : fallback.size}
  } catch {
    return fallback
  }
}

/** Снимает служебные префиксы новых функций: _xlfn.XLOOKUP -> XLOOKUP. */
export function stripXlfn(formula: string): string {
  return formula.replace(/_xl(?:fn|ws)\./gi, '').replace(/_xlfn\./gi, '')
}

function sheetFromExcelJS(
    ws: AnyWs,
    theme: string[],
    def: DefaultFont,
    sheetIndex: number,
    sheetNames: Set<string>,
    pending: Pending[],
    unknown: Set<string>,
    warnings: ImportWarning[]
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
    if (col && col.width && !col.hidden && c < MAX_COLS) {
      const px = Math.round(col.width * 7 + 5)
      if (Math.abs(px - sheet.defaultColWidth!) > 1) sheet.colState[c] = Math.min(px, 1000)
    }
  })

  ws.eachRow({includeEmpty: true}, (row: any, rowNumber: number) => {
    const r = rowNumber - 1
    if (r >= MAX_ROWS || cells >= MAX_CELLS) {
      truncated = true
      return
    }
    if (row.height && !row.hidden) {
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
          if (live && formula) {
            raw = '=' + formula
            if (v.result !== undefined) {
              pending.push({sheet: sheetIndex, id, cached: res.value, cachedRaw: res.raw})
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

async function parseWithExcelJS(buffer: ArrayBuffer, warnings: ImportWarning[]): Promise<SheetState[]> {
  const ExcelJS = await loadExcelJS()
  const wb = new ExcelJS.Workbook()
  await wb.xlsx.load(buffer)
  const anyWb = wb as any
  const theme = parseThemeColors(anyWb._themes?.theme1)
  const def = await detectDefaultFont(buffer)
  const worksheets: AnyWs[] = anyWb.worksheets.filter((ws: AnyWs) => ws.state !== 'veryHidden')
  const names = new Set<string>(worksheets.map((ws: AnyWs) => String(ws.name).toLowerCase()))
  const pending: Pending[] = []
  const unknown = new Set<string>()
  const sheets = worksheets.map((ws: AnyWs, i: number) =>
    sheetFromExcelJS(ws, theme, def, i, names, pending, unknown, warnings))
  const replaced = verifyFormulas(sheets, pending)
  if (unknown.size) {
    warnings.push({key: 'import.unknownFunctions', params: {list: [...unknown].slice(0, 12).join(', ')}})
  }
  if (replaced) {
    warnings.push({key: 'import.formulasReplaced', params: {count: replaced}})
  }
  return sheets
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
  const isZip = new Uint8Array(buffer.slice(0, 2))[0] === 0x50 // 'PK' — OOXML
  if (isZip && !/\.ods$/i.test(file.name)) {
    try {
      sheets = await parseWithExcelJS(buffer, warnings)
    } catch (e) {
      // нестандартный/strict OOXML — пробуем SheetJS
      warnings.length = 0
      sheets = await parseWithSheetJS(buffer, warnings)
    }
  } else {
    sheets = await parseWithSheetJS(buffer, warnings)
  }
  return {title, sheets: sheets.length ? sheets : [emptySheet()], warnings}
}

/** Совместимое имя. */
export const parseXlsxFile = parseSpreadsheetFile
