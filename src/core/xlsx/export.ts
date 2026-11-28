// Экспорт документа в .xlsx (ExcelJS) и .csv.
// Сетка 1:1 (A1 таблицы = A1 файла), формулы живые с кэшем результата, значения
// типизированы (числа/даты/проценты/логика/ошибки), стили, форматы, размеры,
// объединения, закрепление областей.

import type {AppState, CellStyles, SheetState} from '@/redux/types'
import {createEvaluator} from '@core/formula/evaluator'
import type {Evaluator} from '@core/formula/evaluator'
import {FormulaError, dateTextKind, parseDateText, parseNumberText, rawToValue} from '@core/formula/values'
import type {CellValue} from '@core/formula/values'
import {SheetDisplay} from '@core/format/display'
import {loadExcelJS} from '@core/xlsx/lib'
import {toExcelStyle} from '@core/xlsx/styles'
import type {DefaultFont} from '@core/xlsx/styles'

const DEFAULT_FONT: DefaultFont = {name: 'Calibri', size: 11}
const DEFAULT_COL_PX = 120
const DEFAULT_ROW_PX = 24
const TABLE_COLOR = '#3C74FF'
const TABLE_ALT = '#EEF3FF'

// Функции, которые в файле должны храниться с префиксом _xlfn. (Excel 2010+)
const XLFN = new Set([
  'XLOOKUP', 'XMATCH', 'IFS', 'SWITCH', 'CONCAT', 'TEXTJOIN', 'MAXIFS', 'MINIFS', 'IFNA',
  'FILTER', 'SORT', 'UNIQUE', 'SEQUENCE', 'TEXTBEFORE', 'TEXTAFTER', 'DAYS', 'ISOWEEKNUM',
  'CEILING.MATH', 'FLOOR.MATH', 'STDEV.S', 'STDEV.P', 'VAR.S', 'VAR.P', 'MODE.SNGL', 'RANK.EQ',
  'PERCENTILE.INC', 'QUARTILE.INC', 'NUMBERVALUE', 'UNICHAR', 'XOR', 'CEILING.PRECISE', 'FLOOR.PRECISE'
])

/** Наш синтаксис формулы -> файловый: ';' -> ',', имена в верхний регистр, _xlfn. */
export function toExcelFormula(body: string): string {
  let out = ''
  let i = 0
  while (i < body.length) {
    const ch = body[i]
    if (ch === '"') {
      const j = body.indexOf('"', i + 1)
      const end = j < 0 ? body.length : j + 1
      out += body.slice(i, end)
      i = end
      continue
    }
    if (ch === "'") {
      // имя листа в кавычках копируем как есть
      const j = body.indexOf("'", i + 1)
      const end = j < 0 ? body.length : j + 1
      out += body.slice(i, end)
      i = end
      continue
    }
    const m = /^[A-Za-zА-Яа-яЁёІіЇїЄєҐґ_$][\wА-Яа-яЁёІіЇїЄєҐґ.$]*/.exec(body.slice(i))
    if (m) {
      const word = m[0]
      const next = body[i + word.length]
      if (next === '(') {
        const up = word.toUpperCase()
        out += (XLFN.has(up) ? '_xlfn.' : '') + up
      } else if (next === '!') {
        out += word // имя листа
      } else {
        out += word.toUpperCase()
      }
      i += word.length
      continue
    }
    out += ch === ';' ? ',' : ch
    i++
  }
  return out
}

/** Значение ячейки для файла + формат по умолчанию (для дат/процентов). */
function plainValue(raw: string): {value: unknown; numFmt?: string} {
  if (raw.startsWith("'")) return {value: raw.slice(1)}
  const v = rawToValue(raw)
  if (v instanceof FormulaError) return {value: {error: v.text}}
  if (typeof v === 'boolean') return {value: v}
  if (typeof v === 'number') {
    const kind = dateTextKind(raw)
    if (kind && parseDateText(raw) !== null) {
      return {
        value: v,
        numFmt: kind === 'time' ? 'hh:mm:ss' : kind === 'datetime' ? 'dd.mm.yyyy hh:mm' : 'dd.mm.yyyy'
      }
    }
    if (raw.trim().endsWith('%') && parseNumberText(raw) !== null) {
      const dec = (raw.split(/[.,]/)[1] || '').replace('%', '').length
      return {value: v, numFmt: dec ? '0.' + '0'.repeat(dec) + '%' : '0%'}
    }
    return {value: v}
  }
  return {value: v ?? ''}
}

function resultOf(v: CellValue): unknown {
  if (v instanceof FormulaError) return {error: v.text}
  return v === null ? '' : v
}

/** Оформление таблиц-объектов (шапка, зебра, рамка) — вшиваем в стили ячеек. */
function tableStyles(sheet: SheetState): Record<string, CellStyles> {
  const out: Record<string, CellStyles> = {}
  const side = {style: 'medium' as const, color: TABLE_COLOR}
  for (const t of sheet.tables || []) {
    const {r1, c1, r2, c2} = t.range
    for (let r = r1; r <= r2; r++) {
      for (let c = c1; c <= c2; c++) {
        const st: CellStyles = {border: {}}
        if (r === r1) {
          st.backgroundColor = TABLE_COLOR
          st.color = '#FFFFFF'
          st.fontWeight = 'bold'
        } else if ((r - r1) % 2 === 0) {
          st.backgroundColor = TABLE_ALT
        }
        if (r === r1) st.border!.top = side
        if (r === r2) st.border!.bottom = side
        if (c === c1) st.border!.left = side
        if (c === c2) st.border!.right = side
        out[`${r}:${c}`] = st
      }
    }
  }
  return out
}

/** Стиль ячейки поверх оформления таблицы (явный стиль пользователя главнее). */
function mergeStyles(base: CellStyles | undefined, own: CellStyles | undefined): CellStyles | undefined {
  if (!base) return own
  if (!own) return base
  return {...base, ...own, border: {...base.border, ...own.border}}
}

/** Имя листа для Excel: без запрещённых символов, не длиннее 31, уникальное. */
export function safeSheetName(name: string, used: Set<string>): string {
  const base = (name || 'Sheet').replace(/[\\/?*[\]:]/g, ' ').trim().slice(0, 31) || 'Sheet'
  let n = base
  let i = 2
  while (used.has(n.toLowerCase())) {
    const suffix = ` (${i++})`
    n = base.slice(0, 31 - suffix.length) + suffix
  }
  used.add(n.toLowerCase())
  return n
}

/* eslint-disable @typescript-eslint/no-explicit-any */
function writeSheet(
    wb: any,
    sheet: SheetState,
    index: number,
    name: string,
    ev: Evaluator
): void {
  const colPx = sheet.defaultColWidth || DEFAULT_COL_PX
  const rowPx = sheet.defaultRowHeight || DEFAULT_ROW_PX
  const freeze = sheet.freeze && (sheet.freeze.rows || sheet.freeze.cols)
    ? [{state: 'frozen', xSplit: sheet.freeze.cols, ySplit: sheet.freeze.rows}]
    : []
  const ws = wb.addWorksheet(name, {
    views: freeze,
    properties: {
      defaultColWidth: Math.max(1, (colPx - 5) / 7),
      defaultRowHeight: rowPx * 0.75
    }
  })
  const tStyles = tableStyles(sheet)
  const ids = new Set([...Object.keys(sheet.dataState), ...Object.keys(sheet.stylesState), ...Object.keys(tStyles)])
  for (const id of ids) {
    const [r, c] = id.split(':').map(Number)
    const raw = sheet.dataState[id] ?? ''
    let style = mergeStyles(tStyles[id], sheet.stylesState[id])
    const cell = ws.getCell(r + 1, c + 1)
    if (raw.startsWith('=') && raw.slice(1).trim() !== '') {
      cell.value = {formula: toExcelFormula(raw.slice(1)), result: resultOf(ev.cell(index, r, c))}
    } else if (raw !== '') {
      const {value, numFmt} = plainValue(raw)
      cell.value = value
      if (numFmt && !style?.numFmt) style = {...style, numFmt}
    }
    const xs = toExcelStyle(style, DEFAULT_FONT)
    if (xs) cell.style = xs
  }
  for (const [c, px] of Object.entries(sheet.colState)) {
    ws.getColumn(+c + 1).width = Math.max(0.5, (px - 5) / 7)
  }
  for (const [r, px] of Object.entries(sheet.rowState)) {
    ws.getRow(+r + 1).height = px * 0.75
  }
  for (const m of sheet.merges || []) {
    ws.mergeCells(m.r1 + 1, m.c1 + 1, m.r2 + 1, m.c2 + 1)
  }
}
/* eslint-enable @typescript-eslint/no-explicit-any */

/** Собирает книгу ExcelJS из документа (без скачивания — удобно для тестов). */
export async function buildWorkbook(state: AppState) {
  const ExcelJS = await loadExcelJS()
  const wb = new ExcelJS.Workbook()
  wb.creator = 'Mini Excel'
  wb.created = new Date()
  // Excel пересчитает формулы при открытии
  ;(wb as unknown as {calcProperties: Record<string, unknown>}).calcProperties = {fullCalcOnLoad: true}
  const ev = createEvaluator(state.sheets)
  const used = new Set<string>()
  // сначала считаем всё сверху вниз, чтобы длинные цепочки не уходили в глубокую рекурсию
  state.sheets.forEach((s, i) => {
    Object.keys(s.dataState)
        .map(id => id.split(':').map(Number))
        .sort((a, b) => a[0] - b[0] || a[1] - b[1])
        .forEach(([r, c]) => ev.cell(i, r, c))
  })
  state.sheets.forEach((sheet, i) => {
    writeSheet(wb, sheet, i, safeSheetName(sheet.name, used), ev)
  })
  if (state.activeSheet > 0) {
    ;(wb as unknown as {views: unknown[]}).views = [{activeTab: state.activeSheet}]
  }
  return wb
}

export async function exportXlsxBuffer(state: AppState): Promise<ArrayBuffer> {
  const wb = await buildWorkbook(state)
  return (await wb.xlsx.writeBuffer()) as ArrayBuffer
}

function fileBase(state: AppState): string {
  return (state.title || 'Book').replace(/[\\/:*?"<>|]/g, ' ').trim() || 'Book'
}

function download(blob: Blob, name: string): void {
  const url = URL.createObjectURL(blob)
  const a = document.createElement('a')
  a.href = url
  a.download = name
  document.body.append(a)
  a.click()
  a.remove()
  setTimeout(() => URL.revokeObjectURL(url), 2000)
}

export async function exportXlsx(state: AppState): Promise<void> {
  const buf = await exportXlsxBuffer(state)
  download(new Blob([buf], {type: 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}),
      `${fileBase(state)}.xlsx`)
}

/** CSV активного листа: показанные значения, разделитель по локали, BOM для Excel. */
export function sheetToCsv(state: AppState, delimiter: string): string {
  const sheet = state.sheets[state.activeSheet]
  const display = new SheetDisplay(state.sheets)
  let maxR = -1
  let maxC = -1
  for (const id of Object.keys(sheet.dataState)) {
    const [r, c] = id.split(':').map(Number)
    if (r > maxR) maxR = r
    if (c > maxC) maxC = c
  }
  const lines: string[] = []
  for (let r = 0; r <= maxR; r++) {
    const line: string[] = []
    for (let c = 0; c <= maxC; c++) {
      const text = display.cell(state.activeSheet, r, c).text
      line.push(/["\n\r]/.test(text) || text.includes(delimiter) ? `"${text.replace(/"/g, '""')}"` : text)
    }
    lines.push(line.join(delimiter))
  }
  return lines.join('\r\n')
}

export function exportCsv(state: AppState, delimiter = ','): void {
  const csv = '﻿' + sheetToCsv(state, delimiter)
  const name = `${fileBase(state)} - ${state.sheets[state.activeSheet].name}.csv`
  download(new Blob([csv], {type: 'text/csv;charset=utf-8'}), name)
}
