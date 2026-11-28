// Экспорт документа в .xlsx (ExcelJS) и .csv.
// Сетка 1:1 (A1 таблицы = A1 файла), формулы живые с кэшем результата, значения
// типизированы (числа/даты/проценты/логика/ошибки), стили, форматы, размеры,
// объединения, закрепление областей.

import type {AppState, CFRule, CFStyle, CellRange, CellStyles, ColumnFilter, PivotTable, SheetState, SparklineGroup} from '@/redux/types'
import {createEvaluator, mayReturnArray} from '@core/formula/evaluator'
import type {Evaluator} from '@core/formula/evaluator'
import {parseFormula} from '@core/formula/parser'
import type {Node} from '@core/formula/parser'
import {colToLetters} from '@core/formula/cellRef'
import {quoteSheetName, renameSheetInFormula} from '@core/formula/refShift'
import {FormulaError, dateTextKind, parseDateText, parseNumberText, rawToValue} from '@core/formula/values'
import type {CellValue} from '@core/formula/values'
import {SheetDisplay} from '@core/format/display'
import {chartLayout} from '@core/chart/data'
import {chartDataFromRange} from '@core/chart/data'
import {loadExcelJS} from '@core/xlsx/lib'
import {cssToRgb} from '@core/xlsx/styles'
import {toExcelStyle} from '@core/xlsx/styles'
import type {DefaultFont} from '@core/xlsx/styles'
import {CHART_H, CHART_W, chartXml, drawingXml} from '@core/xlsx/charts'
import {filterColumnXml, isFilterActive} from '@core/format/filter'
import {sparklineCells} from '@core/chart/sparkline'
import {pivotCacheXml, pivotExportable, pivotTableXml} from '@core/xlsx/pivotXml'
import type {PivotFieldInfo} from '@core/xlsx/pivotXml'
import {defaultThresholds, ICON_SETS} from '@core/format/icons'
import type {ChartExport, ChartPlacement} from '@core/xlsx/charts'

const DEFAULT_FONT: DefaultFont = {name: 'Calibri', size: 11}
const DEFAULT_COL_PX = 120
const DEFAULT_ROW_PX = 24
const TABLE_COLOR = '#3C74FF'
const TABLE_ALT = '#EEF3FF'

// Функции, которые в файле должны храниться с префиксом _xlfn. (Excel 2010+);
// SORT и FILTER — с двойным _xlfn._xlws.
const XLFN = new Set([
  'XLOOKUP', 'XMATCH', 'IFS', 'SWITCH', 'CONCAT', 'TEXTJOIN', 'MAXIFS', 'MINIFS', 'IFNA',
  'UNIQUE', 'SEQUENCE', 'TEXTBEFORE', 'TEXTAFTER', 'DAYS', 'ISOWEEKNUM',
  'CEILING.MATH', 'FLOOR.MATH', 'STDEV.S', 'STDEV.P', 'VAR.S', 'VAR.P', 'MODE.SNGL', 'RANK.EQ',
  'PERCENTILE.INC', 'QUARTILE.INC', 'NUMBERVALUE', 'UNICHAR', 'XOR', 'CEILING.PRECISE', 'FLOOR.PRECISE',
  'SORTBY', 'RANDARRAY', 'VSTACK', 'HSTACK', 'TOCOL', 'TOROW', 'TAKE', 'DROP', 'CHOOSECOLS',
  'CHOOSEROWS', 'TEXTSPLIT', 'ANCHORARRAY', 'SINGLE', 'LET', 'LAMBDA', 'ISOMITTED', 'MAP', 'REDUCE',
  'SCAN', 'BYROW', 'BYCOL', 'MAKEARRAY'
])

/** Имена параметров LET/LAMBDA в формуле (в файле они пишутся как _xlpm.x). */
function lambdaParams(body: string): Set<string> {
  const out = new Set<string>()
  let root: Node
  try {
    root = parseFormula(body)
  } catch {
    return out
  }
  const walk = (n: Node): void => {
    switch (n.k) {
      case 'call':
        if (n.name === 'LET') n.args.forEach((a, i) => i % 2 === 0 && i < n.args.length - 1 && a.k === 'name' && out.add(a.name.toUpperCase()))
        if (n.name === 'LAMBDA') n.args.slice(0, -1).forEach(a => a.k === 'name' && out.add(a.name.toUpperCase()))
        n.args.forEach(walk)
        break
      case 'invoke':
        walk(n.fn)
        n.args.forEach(walk)
        break
      case 'un': case 'pct': case 'ii':
        walk(n.a)
        break
      case 'bin':
        walk(n.a)
        walk(n.b)
        break
      case 'array':
        n.rows.forEach(r => r.forEach(walk))
        break
    }
  }
  walk(root)
  return out
}
const XLWS = new Set(['SORT', 'FILTER'])

const SPILL_REF = /((?:'(?:[^']|'')+'|[A-Za-zА-Яа-яЁёІіЇїЄєҐґ_][\wА-Яа-яЁёІіЇїЄєҐґ.]*)!)?(\$?[A-Za-z]{1,3}\$?\d+)#/g
const AT_REF = /@((?:(?:'(?:[^']|'')+'|[A-Za-zА-Яа-яЁёІіЇїЄєҐґ_][\wА-Яа-яЁёІіЇїЄєҐґ.]*)!)?\$?[A-Za-z]{1,3}\$?\d+(?::\$?[A-Za-z]{1,3}\$?\d+)?)/g

/** Закрывающая скобка, парная открывающей в позиции i (с учётом строк). */
function closingParen(s: string, i: number): number {
  let depth = 0
  let inStr = false
  for (let k = i; k < s.length; k++) {
    const ch = s[k]
    if (ch === '"') inStr = !inStr
    if (inStr) continue
    if (ch === '(') depth++
    else if (ch === ')' && --depth === 0) return k
  }
  return -1
}

/** A1# -> ANCHORARRAY(A1), @x -> SINGLE(x); «@» в начале формулы просто снимается. */
function arrayOperators(body: string): string {
  let b = body.trim()
  // формула «@...» целиком — это старая формула с неявным пересечением: Excel сам его применит
  if (b.startsWith('@(') && closingParen(b, 1) === b.length - 1) b = b.slice(2, -1)
  else if (/^@[^@(]*$/.test(b) && !/[(,;+\-*/^&<>=]/.test(b.slice(1))) b = b.slice(1)
  return b.split(/("(?:[^"]|"")*")/).map((part, i) => {
    if (i % 2) return part
    let out = part.replace(SPILL_REF, (_m, sheet: string | undefined, ref: string) => `ANCHORARRAY(${sheet || ''}${ref})`)
    out = out.replace(AT_REF, (_m, ref: string) => `SINGLE(${ref})`)
    out = out.replace(/@\(/g, 'SINGLE(')
    return out
  }).join('')
}

/** Наш синтаксис формулы -> файловый: ';' -> ',', имена в верхний регистр, _xlfn. */
export function toExcelFormula(source: string): string {
  const body = /[#@]/.test(source) ? arrayOperators(source) : source
  const params = /LET|LAMBDA/i.test(body) ? lambdaParams(body) : new Set<string>()
  let out = ''
  let i = 0
  // внутри {..} ';' — разделитель строк массива, он в файле тот же
  let braces = 0
  while (i < body.length) {
    const ch = body[i]
    if (ch === '{') braces++
    else if (ch === '}') braces = Math.max(0, braces - 1)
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
      if (params.has(word.toUpperCase()) && next !== '!') {
        out += '_xlpm.' + word // параметр LET/LAMBDA (и вызов f(3) лямбды из переменной)
      } else if (next === '(') {
        const up = word.toUpperCase()
        out += (XLWS.has(up) ? '_xlfn._xlws.' : XLFN.has(up) ? '_xlfn.' : '') + up
      } else if (next === '!') {
        out += word // имя листа
      } else if (/^[A-Za-z]{1,3}\d+$|^\$|^(TRUE|FALSE)$/i.test(word) || /^[A-Za-z]{1,3}$/.test(word)) {
        out += word.toUpperCase() // ссылки и логические значения
      } else {
        out += word // имена (Ставка) — как есть
      }
      i += word.length
      continue
    }
    out += ch === ';' && !braces ? ',' : ch
    i++
  }
  return out
}

/** Значение ячейки для файла + формат по умолчанию (для дат/процентов). */
function plainValue(raw: string): {value: unknown; numFmt?: string} {
  if (raw.startsWith("'")) return {value: raw.slice(1)}
  const v = rawToValue(raw)
  if (v instanceof FormulaError) return {value: FILE_ERRORS.has(v.text) ? {error: v.text} : v.text}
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

// новые ошибки (#SPILL!, #CALC!) Excel не принимает как кэш значения ячейки
const FILE_ERRORS = new Set(['#NULL!', '#DIV/0!', '#VALUE!', '#REF!', '#NAME?', '#NUM!', '#N/A'])

function resultOf(v: CellValue): unknown {
  if (v instanceof FormulaError) return FILE_ERRORS.has(v.text) ? {error: v.text} : undefined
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

const addr = (r: number, c: number) => `${colToLetters(c)}${r + 1}`
const rangeAddr = (g: CellRange) => g.r1 === g.r2 && g.c1 === g.c2
  ? addr(g.r1, g.c1)
  : `${addr(g.r1, g.c1)}:${addr(g.r2, g.c2)}`

/** Сведения для пост-обработки zip (то, чего не умеет ExcelJS). */
interface SheetMeta {
  /** Адреса якорей динамических массивов (cm="1"). */
  dynamic: string[]
  /** Гистограммы по приоритету: для x14-расширения (отрицательные значения и ось). */
  dataBars: Array<{priority: number; negative: string}>
  /** Отборы автофильтра: номер столбца внутри диапазона -> значения. */
  filters: Array<{colId: number; filter: ColumnFilter}>
  charts: Array<ChartExport & ChartPlacement>
  /** Спарклайны (x14-расширение листа). */
  sparklines: SparklineGroup[]
  /** Сводные таблицы (живые, с кэшем refreshOnLoad). */
  pivots: Array<{pivot: PivotTable; fields: PivotFieldInfo[]; sourceSheet: string; captions: string[]}>
  sheetName: string
  colSize: (i: number) => number
  rowSize: (i: number) => number
}

/** Значение-операнд правила/проверки для файла: формула, число или "текст". */
function operandOut(text: string | undefined): string {
  const t = String(text ?? '').trim()
  if (t.startsWith('=')) return toExcelFormula(t.slice(1))
  const n = parseNumberText(t)
  if (n !== null) return String(n)
  const d = parseDateText(t)
  if (d !== null) return String(d)
  return `"${t.replace(/"/g, '""')}"`
}

function dxfStyle(st: CFStyle | undefined): any {
  const out: any = {}
  if (!st) return out
  const font: any = {}
  const color = cssToRgb(st.color)
  if (color) font.color = {argb: 'FF' + color}
  if (st.fontWeight === 'bold') font.bold = true
  if (st.fontStyle === 'italic') font.italic = true
  if (st.textDecoration?.includes('underline')) font.underline = true
  if (st.textDecoration?.includes('line-through')) font.strike = true
  if (Object.keys(font).length) out.font = font
  const bg = cssToRgb(st.backgroundColor)
  if (bg) out.fill = {type: 'pattern', pattern: 'solid', bgColor: {argb: 'FF' + bg}}
  return out
}

/** Наше правило -> правило ExcelJS (повторы/пустые — через формулу: ExcelJS их не пишет). */
function cfRuleOut(rule: CFRule, g: CellRange, priority: number): any | null {
  const tl = addr(g.r1, g.c1)
  const abs = `$${colToLetters(g.c1)}$${g.r1 + 1}:$${colToLetters(g.c2)}$${g.r2 + 1}`
  switch (rule.type) {
    case 'cellIs': {
      const formulae = [operandOut(rule.formula1)]
      if (rule.formula2 !== undefined && ['between', 'notBetween'].includes(rule.operator)) formulae.push(operandOut(rule.formula2))
      return {type: 'cellIs', operator: rule.operator, formulae, style: dxfStyle(rule.style), priority}
    }
    case 'containsText': {
      // ExcelJS не пишет атрибут text, без него Excel правило выбрасывает — пишем формулой, как сам Excel
      const q = `"${rule.text.replace(/"/g, '""')}"`
      const f = rule.operator === 'beginsWith' ? `LEFT(${tl},LEN(${q}))=${q}`
        : rule.operator === 'endsWith' ? `RIGHT(${tl},LEN(${q}))=${q}`
          : rule.operator === 'notContains' ? `ISERROR(SEARCH(${q},${tl}))`
            : `NOT(ISERROR(SEARCH(${q},${tl})))`
      return {type: 'expression', priority, style: dxfStyle(rule.style), formulae: [f]}
    }
    case 'top10':
      return {type: 'top10', rank: rule.rank, percent: !!rule.percent, bottom: !!rule.bottom, style: dxfStyle(rule.style), priority}
    case 'aboveAverage':
      return {type: 'aboveAverage', aboveAverage: !rule.below, style: dxfStyle(rule.style), priority}
    case 'duplicateValues':
      return {
        type: 'expression', priority, style: dxfStyle(rule.style),
        formulae: [`AND(${tl}<>"",COUNTIF(${abs},${tl})${rule.unique ? '=1' : '>1'})`]
      }
    case 'blanks':
      return {type: 'expression', priority, style: dxfStyle(rule.style), formulae: [`LEN(TRIM(${tl}))${rule.not ? '>0' : '=0'}`]}
    case 'expression':
      return {type: 'expression', priority, style: dxfStyle(rule.style), formulae: [toExcelFormula(rule.formula.replace(/^=/, ''))]}
    case 'colorScale': {
      const cfvo = rule.colors.length > 2
        ? [{type: 'min'}, {type: 'percentile', value: 50}, {type: 'max'}]
        : [{type: 'min'}, {type: 'max'}]
      return {type: 'colorScale', priority, cfvo, color: rule.colors.map(c => ({argb: 'FF' + (cssToRgb(c) || 'FFFFFF')}))}
    }
    case 'dataBar':
      return {
        type: 'dataBar', priority, cfvo: [{type: 'min'}, {type: 'max'}],
        color: {argb: 'FF' + (cssToRgb(rule.color) || '638EC6')}, gradient: true
      }
    case 'iconSet': {
      const n = ICON_SETS[rule.set].length
      const th = rule.thresholds && rule.thresholds.length === n - 1 ? rule.thresholds : defaultThresholds(n)
      const type = rule.kind === 'number' ? 'num' : rule.kind || 'percent'
      return {
        type: 'iconSet', priority, iconSet: rule.set, reverse: !!rule.reverse, showValue: rule.showValue !== false,
        cfvo: [{type: 'percent', value: 0}, ...th.map(value => ({type, value}))]
      }
    }
    default:
      return null
  }
}

/** Значения формул/операндов проверки данных для файла. */
function validationOut(v: NonNullable<SheetState['validations']>[number]): any {
  const out: any = {
    type: v.type,
    allowBlank: v.allowBlank !== false,
    showErrorMessage: true,
    errorStyle: v.errorStyle || 'stop'
  }
  if (v.errorTitle) out.errorTitle = v.errorTitle
  if (v.error) out.error = v.error
  if (v.prompt) {
    out.prompt = v.prompt
    out.showInputMessage = true
  }
  if (v.type === 'list') {
    const f = String(v.formula1).trim()
    out.formulae = [f.startsWith('=') ? toExcelFormula(f.slice(1)) : `"${f.replace(/"/g, '')}"`]
    return out
  }
  if (v.type === 'custom') {
    out.formulae = [toExcelFormula(String(v.formula1).replace(/^=/, ''))]
    return out
  }
  out.operator = v.operator || 'between'
  const vals = [v.formula1, ...(['between', 'notBetween'].includes(out.operator) ? [v.formula2 ?? v.formula1] : [])]
  if (v.type === 'date' && vals.every(x => !String(x).trim().startsWith('='))) {
    // ExcelJS пишет даты из Date
    out.formulae = vals.map(x => {
      const n = rawToValue(String(x))
      return new Date(Math.round(((typeof n === 'number' ? n : 0) - 25569) * 86400000))
    })
    return out
  }
  if (v.type === 'date' || v.type === 'time') out.type = 'decimal' // даты — числа; формулу ExcelJS в date не запишет
  out.formulae = vals.map(x => operandOut(x))
  return out
}

/* eslint-disable @typescript-eslint/no-explicit-any */
function writeSheet(
    wb: any,
    sheet: SheetState,
    index: number,
    name: string,
    ev: Evaluator,
    display: SheetDisplay,
    sheetNames: Map<string, string>
): SheetMeta {
  const meta: SheetMeta = {
    dynamic: [], dataBars: [], filters: [], charts: [], sparklines: sheet.sparklines || [], pivots: [], sheetName: name,
    colSize: () => 0, rowSize: () => 0
  }
  // формулы ссылаются на имена листов, которые в файле могли поменяться (запрещённые символы)
  const fileFormula = (raw: string) => {
    let f = raw
    for (const [from, to] of sheetNames) if (from !== to) f = renameSheetInFormula(f, from, to)
    return toExcelFormula(f.slice(1))
  }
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
      const result = resultOf(ev.cell(index, r, c))
      let dynamic = false
      try {
        dynamic = mayReturnArray(parseFormula(raw.slice(1)), n => (wb.__names as Map<string, string>)?.get(n.toUpperCase()))
      } catch {
        dynamic = false
      }
      const spill = dynamic ? ev.spillRangeOf(index, r, c) : null
      if (dynamic) {
        // динамический массив: t="array" + cm="1" (метаданные дописываются в zip)
        const ref = spill ? rangeAddr(spill) : addr(r, c)
        cell.value = {formula: fileFormula(raw), result, shareType: 'array', ref}
        meta.dynamic.push(addr(r, c))
        if (spill) {
          // Excel хранит в ячейках разлива последние значения
          for (let i = spill.r1; i <= spill.r2; i++) {
            for (let j = spill.c1; j <= spill.c2; j++) {
              if (i === r && j === c) continue
              const v = ev.cell(index, i, j)
              ws.getCell(i + 1, j + 1).value = v instanceof FormulaError
                ? (FILE_ERRORS.has(v.text) ? {error: v.text} : null)
                : v
            }
          }
        }
      } else {
        cell.value = {formula: fileFormula(raw), result}
      }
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
  // примечания
  for (const [id, text] of Object.entries(sheet.comments || {})) {
    const [r, c] = id.split(':').map(Number)
    ws.getCell(r + 1, c + 1).note = text
  }
  // скрытые строки и столбцы
  for (const r of Object.keys(sheet.hiddenRows || {})) ws.getRow(+r + 1).hidden = true
  for (const c of Object.keys(sheet.hiddenCols || {})) ws.getColumn(+c + 1).hidden = true
  // проверка данных
  for (const v of sheet.validations || []) {
    ws.dataValidations.add(rangeAddr(v.range), validationOut(v))
  }
  // условное форматирование: первое правило в списке — с наивысшим приоритетом
  ;(sheet.condFormats || []).forEach((cf, i) => {
    const rule = cfRuleOut(cf.rule, cf.range, i + 1)
    if (cf.rule.type === 'dataBar') meta.dataBars.push({priority: i + 1, negative: cssToRgb(cf.rule.negativeColor || '#FF0000') || 'FF0000'})
    if (rule) ws.addConditionalFormatting({ref: rangeAddr(cf.range), rules: [rule]})
  })
  // автофильтр (отборы дописываются в zip)
  if (sheet.autoFilter) {
    const g = sheet.autoFilter.range
    ws.autoFilter = rangeAddr(g)
    for (const [c, f] of Object.entries(sheet.autoFilter.columns || {})) {
      if (+c >= g.c1 && +c <= g.c2 && isFilterActive(f)) meta.filters.push({colId: +c - g.c1, filter: f})
    }
  }
  // графики
  const colW = (i: number) => (sheet.hiddenCols?.[i] ? 0 : sheet.colState[i] ?? colPx)
  const rowH = (i: number) => (sheet.hiddenRows?.[i] ? 0 : sheet.rowState[i] ?? rowPx)
  meta.colSize = colW
  meta.rowSize = rowH
  const read = (r: number, c: number) => {
    const d = display.cell(index, r, c)
    return {text: d.text, value: d.value}
  }
  ;(sheet.charts || []).forEach((chart, i) => {
    const lay = chartLayout(chart.range, read)
    const data = chartDataFromRange(sheet, chart.range, read)
    meta.charts.push({
      type: chart.type,
      title: chart.title,
      sheetName: name,
      cat: lay.cat,
      labels: data.labels,
      ...(data.xs ? {xs: data.xs} : {}),
      ...(chart.secondary?.length ? {secondary: chart.secondary} : {}),
      series: lay.series.map((s, k) => ({
        val: s.val,
        name: s.name,
        values: (data.series || [{values: data.values}])[k]?.values || [],
        seriesName: s.name ? read(s.name.r, s.name.c).text : ''
      })),
      // позиция карточки в листе: x/y от начала сетки (без шапок)
      x: typeof chart.x === 'number' ? Math.max(0, chart.x - 46) : 60 + (i % 2) * 350,
      y: typeof chart.y === 'number' ? Math.max(0, chart.y - 22) : 60 + Math.floor(i / 2) * 250,
      w: CHART_W,
      h: CHART_H
    })
  })
  return meta
}
/* eslint-enable @typescript-eslint/no-explicit-any */

/** Собирает книгу ExcelJS из документа (без скачивания — удобно для тестов). */
export async function buildWorkbook(state: AppState) {
  return (await buildWorkbookMeta(state)).wb
}

async function buildWorkbookMeta(state: AppState) {
  const ExcelJS = await loadExcelJS()
  const wb = new ExcelJS.Workbook()
  ;(wb as unknown as {__names: Map<string, string>}).__names =
    new Map((state.names || []).map(n => [n.name.toUpperCase(), n.ref]))
  wb.creator = 'Mini Excel'
  wb.created = new Date()
  // Excel пересчитает формулы при открытии
  ;(wb as unknown as {calcProperties: Record<string, unknown>}).calcProperties = {fullCalcOnLoad: true}
  const ev = createEvaluator(state.sheets, state.names)
  const display = new SheetDisplay(state.sheets, ev, state.names)
  const used = new Set<string>()
  // сначала считаем всё сверху вниз, чтобы длинные цепочки не уходили в глубокую рекурсию
  state.sheets.forEach((s, i) => {
    Object.keys(s.dataState)
        .map(id => id.split(':').map(Number))
        .sort((a, b) => a[0] - b[0] || a[1] - b[1])
        .forEach(([r, c]) => ev.cell(i, r, c))
  })
  const fileNames = state.sheets.map(s => safeSheetName(s.name, used))
  const sheetNames = new Map(state.sheets.map((s, i) => [s.name, fileNames[i]]))
  const metas = state.sheets.map((sheet, i) => writeSheet(wb, sheet, i, fileNames[i], ev, display, sheetNames))
  // сводные: поля источника и подписи значений (как в ячейках вывода)
  state.sheets.forEach((sheet, i) => {
    for (const p of sheet.pivots || []) {
      if (!pivotExportable(p) || !p.area) continue
      const src = state.sheets.findIndex(s => s.name.toLowerCase() === p.source.sheet.toLowerCase())
      if (src < 0) continue
      const g = p.source.range
      const fields: PivotFieldInfo[] = []
      for (let c = g.c1; c <= g.c2; c++) {
        const name = display.cell(src, g.r1, c).text.trim() || `#${c - g.c1 + 1}`
        const seen = new Map<string, string | number>()
        let numeric = true
        let min = Infinity
        let max = -Infinity
        for (let r = g.r1 + 1; r <= g.r2; r++) {
          const d = display.cell(src, r, c)
          if (d.text === '') continue
          if (typeof d.value === 'number') {
            min = Math.min(min, d.value)
            max = Math.max(max, d.value)
            if (!seen.has('n' + d.value)) seen.set('n' + d.value, d.value)
          } else {
            numeric = false
            const s = String(d.value)
            if (!seen.has('s' + s)) seen.set('s' + s, s)
          }
        }
        // порядок элементов как в нашей сводной: числа по значению, текст по алфавиту
        const items = [...seen.values()].sort((x, y) => (typeof x === 'number' && typeof y === 'number' ? x - y
          : typeof x === 'number' ? -1 : typeof y === 'number' ? 1 : String(x).localeCompare(String(y))))
        fields.push({name, items, numeric, ...(numeric && isFinite(min) ? {min, max} : {})})
      }
      // имена полей кэша должны быть уникальны
      const used = new Set<string>()
      for (const f of fields) {
        let n = f.name
        for (let k = 2; used.has(n.toLowerCase()); k++) n = `${f.name}${k}`
        used.add(n.toLowerCase())
        f.name = n
      }
      const lead = Math.max(1, p.rows.length)
      const a = p.area
      const captions = p.values.map((v, vi) => {
        const at = !p.cols.length ? [a.r1 + (p.values.length > 1 ? 1 : 0), a.c1 + lead + vi]
          : p.values.length > 1 ? [a.r1 + 1, a.c1 + lead + vi] : [a.r1, a.c1]
        const text = sheet.dataState[`${at[0]}:${at[1]}`] || `${v.agg} ${fields[v.field]?.name || ''}`
        return text.replace(/^'/, '')
      })
      metas[i].pivots.push({pivot: p, fields, sourceSheet: fileNames[src], captions})
    }
  })
  if (state.activeSheet > 0) {
    ;(wb as unknown as {views: unknown[]}).views = [{activeTab: state.activeSheet}]
  }
  const names = (state.names || []).map(n => {
    let ref = '=' + n.ref
    for (const [from, to] of sheetNames) if (from !== to) ref = renameSheetInFormula(ref, from, to)
    return {name: n.name, ref: toExcelFormula(ref.slice(1))}
  })
  return {wb, metas, names}
}

export async function exportXlsxBuffer(state: AppState): Promise<ArrayBuffer> {
  const {wb, metas, names} = await buildWorkbookMeta(state)
  const buf = (await wb.xlsx.writeBuffer()) as ArrayBuffer
  return postProcess(buf, metas, names)
}

const escXml = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')

const DYNAMIC_METADATA = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  '<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" ' +
  'xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">' +
  '<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" pasteAll="1" ' +
  'pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" clearComments="1" assign="1" ' +
  'coerce="1" cellMeta="1"/></metadataTypes><futureMetadata name="XLDAPR" count="1"><bk><extLst>' +
  '<ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}"><xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/>' +
  '</ext></extLst></bk></futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata></metadata>'

const REL_DRAWING = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing'
const REL_CHART = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart'

function addOverride(types: string, part: string, contentType: string): string {
  if (types.includes(`PartName="${part}"`)) return types
  return types.replace('</Types>', `<Override PartName="${part}" ContentType="${contentType}"/></Types>`)
}

function addRel(rels: string | null, id: string, type: string, target: string): string {
  const base = rels || '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"></Relationships>'
  return base.replace('</Relationships>', `<Relationship Id="${id}" Type="${type}" Target="${target}"/></Relationships>`)
}

/** Свободный rId в файле связей. */
function freeRid(rels: string | null, prefix: string): string {
  let i = 1
  while (rels && rels.includes(`Id="${prefix}${i}"`)) i++
  return `${prefix}${i}`
}

/**
 * Дописывает в zip то, чего не умеет ExcelJS: имена книги, метаданные динамических
 * массивов (cm="1"), отборы автофильтра и графики.
 */
const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'

/**
 * x14-расширение гистограмм (Excel 2010+): без него Excel рисует отрицательные значения
 * короткими положительными полосами, без оси и красного цвета.
 */
function dataBarExt(xml: string, bars: SheetMeta['dataBars'], sheetNo: number): string {
  const exts: string[] = []
  xml = xml.replace(/<conditionalFormatting sqref="([^"]+)">([\s\S]*?)<\/conditionalFormatting>/g, (all, sqref: string, inner: string) => {
    const body = inner.replace(/<cfRule type="dataBar" priority="(\d+)"([^>]*)>([\s\S]*?)<\/cfRule>/g, (m, pr: string, attrs: string, rule: string) => {
      const bar = bars.find(b => b.priority === +pr)
      if (!bar) return m
      const id = `{4A3C1D2E-0000-4000-8000-${(sheetNo * 10000 + +pr).toString(16).toUpperCase().padStart(12, '0')}}`
      exts.push(`<x14:conditionalFormatting xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">` +
        `<x14:cfRule type="dataBar" id="${id}"><x14:dataBar minLength="0" maxLength="100" gradient="1" axisPosition="automatic">` +
        `<x14:cfvo type="autoMin"/><x14:cfvo type="autoMax"/><x14:negativeFillColor rgb="FF${bar.negative}"/>` +
        `<x14:axisColor rgb="FF000000"/></x14:dataBar></x14:cfRule><xm:sqref>${sqref}</xm:sqref></x14:conditionalFormatting>`)
      const clean = rule.replace(/<extLst>[\s\S]*?<\/extLst>/, '')
      return `<cfRule type="dataBar" priority="${pr}"${attrs}>${clean}<extLst><ext uri="{B025F937-C7B1-47D3-B67F-A62EFF666E3E}" xmlns:x14="${X14}"><x14:id>${id}</x14:id></ext></extLst></cfRule>`
    })
    return body === inner ? all : `<conditionalFormatting sqref="${sqref}">${body}</conditionalFormatting>`
  })
  if (!exts.length) return xml
  const block = `<ext uri="{78C0D931-6437-407d-A8EE-F0AAD7539E65}" xmlns:x14="${X14}"><x14:conditionalFormattings>${exts.join('')}</x14:conditionalFormattings></ext>`
  return appendSheetExt(xml, block)
}

/** Дописывает <ext> в extLst листа (это последний элемент worksheet). */
function appendSheetExt(xml: string, block: string): string {
  if (/<\/extLst>\s*<\/worksheet>\s*$/.test(xml)) return xml.replace(/<\/extLst>(\s*<\/worksheet>\s*)$/, block + '</extLst>$1')
  return xml.replace(/<\/worksheet>\s*$/, `<extLst>${block}</extLst></worksheet>`)
}

/** Спарклайны листа -> x14:sparklineGroups. */
function sparklineExt(groups: SparklineGroup[], sheetName: string): string {
  const rgb = (c: string | undefined, def: string) => 'FF' + (cssToRgb(c || def) || def.slice(1))
  const body = groups.map(g => {
    const type = g.type === 'column' ? ' type="column"' : g.type === 'winloss' ? ' type="stacked"' : ''
    const flags = (g.markers ? ' markers="1"' : '') + (g.highLow ? ' high="1" low="1"' : '') + (g.type !== 'line' ? ' negative="1"' : '')
    const neg = rgb(g.negativeColor, '#D00000')
    const lines = sparklineCells(g).map(cell => {
      const f = `${quoteSheetName(g.source.sheet || sheetName)}!${rangeAddr(cell.data)}`
      return `<x14:sparkline><xm:f>${escXml(f)}</xm:f><xm:sqref>${addr(cell.r, cell.c)}</xm:sqref></x14:sparkline>`
    }).join('')
    return `<x14:sparklineGroup${type} displayEmptyCellsAs="gap"${flags}>` +
      `<x14:colorSeries rgb="${rgb(g.color, '#376092')}"/><x14:colorNegative rgb="${neg}"/><x14:colorAxis rgb="FF000000"/>` +
      `<x14:colorMarkers rgb="${rgb(g.color, '#376092')}"/><x14:colorFirst rgb="${neg}"/><x14:colorLast rgb="${neg}"/>` +
      `<x14:colorHigh rgb="${neg}"/><x14:colorLow rgb="${neg}"/>` +
      `<x14:sparklines>${lines}</x14:sparklines></x14:sparklineGroup>`
  }).join('')
  return `<ext uri="{05C60535-1F16-4fd2-B633-F4F36F0B64E0}" xmlns:x14="${X14}">` +
    `<x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel/2006/main">${body}</x14:sparklineGroups></ext>`
}

async function postProcess(
    buf: ArrayBuffer,
    metas: SheetMeta[],
    names: Array<{name: string; ref: string}>
): Promise<ArrayBuffer> {
  const needCharts = metas.some(m => m.charts.length)
  const needDynamic = metas.some(m => m.dynamic.length)
  const needFilters = metas.some(m => m.filters.length)
  const needFix = metas.some(m => m.dataBars.length || m.sparklines.length || m.pivots.length)
  if (!names.length && !needCharts && !needDynamic && !needFilters && !needFix) return buf
  const JSZip = (await import('jszip')).default
  const zip = await JSZip.loadAsync(buf)
  let types = await zip.file('[Content_Types].xml')!.async('string')
  let wbXml = await zip.file('xl/workbook.xml')!.async('string')
  let wbRels = await zip.file('xl/_rels/workbook.xml.rels')!.async('string')

  // пути листов в порядке книги
  const sheetPaths: string[] = []
  for (const m of wbXml.matchAll(/<sheet\b[^>]*r:id="([^"]+)"[^>]*\/>/g)) {
    const t = new RegExp(`Id="${m[1]}"[^>]*Target="([^"]+)"|Target="([^"]+)"[^>]*Id="${m[1]}"`).exec(wbRels)
    const target = t ? (t[1] || t[2]) : ''
    sheetPaths.push(target.startsWith('/') ? target.slice(1) : 'xl/' + target)
  }

  if (names.length) {
    const defs = names.map(n => `<definedName name="${escXml(n.name)}">${escXml(n.ref)}</definedName>`).join('')
    wbXml = wbXml.includes('<definedNames>')
      ? wbXml.replace('<definedNames>', '<definedNames>' + defs)
      : wbXml.includes('<definedNames/>')
        ? wbXml.replace('<definedNames/>', `<definedNames>${defs}</definedNames>`)
        : wbXml.replace('</sheets>', `</sheets><definedNames>${defs}</definedNames>`)
  }

  if (needDynamic) {
    zip.file('xl/metadata.xml', DYNAMIC_METADATA)
    types = addOverride(types, '/xl/metadata.xml', 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml')
    if (!wbRels.includes('relationships/sheetMetadata')) {
      wbRels = addRel(wbRels, freeRid(wbRels, 'rIdMeta'),
          'http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata', 'metadata.xml')
    }
  }

  // фильтр по цвету ссылается на dxf-стиль с этим цветом
  const colorDxf = new Map<string, number>()
  const colors = metas.flatMap(m => m.filters.map(f => f.filter.color).filter((c): c is NonNullable<typeof c> => !!c))
  if (colors.length && zip.file('xl/styles.xml')) {
    let styles = await zip.file('xl/styles.xml')!.async('string')
    const count = Number(/<dxfs\b[^>]*count="(\d+)"/.exec(styles)?.[1] || (styles.match(/<dxf>/g) || []).length)
    const add: string[] = []
    for (const c of colors) {
      const key = `${c.kind}:${c.color}`
      if (colorDxf.has(key)) continue
      const rgb = 'FF' + (cssToRgb(c.color === 'none' ? '#FFFFFF' : c.color) || 'FFFFFF')
      colorDxf.set(key, count + add.length)
      add.push(c.kind === 'font'
        ? `<dxf><font><color rgb="${rgb}"/></font></dxf>`
        : c.color === 'none'
          ? '<dxf><fill><patternFill patternType="none"/></fill></dxf>'
          : `<dxf><fill><patternFill patternType="solid"><fgColor rgb="${rgb}"/><bgColor rgb="${rgb}"/></patternFill></fill></dxf>`)
    }
    const total = count + add.length
    if (/<dxfs\b[^>]*\/>/.test(styles)) styles = styles.replace(/<dxfs\b[^>]*\/>/, `<dxfs count="${total}">${add.join('')}</dxfs>`)
    else if (/<dxfs\b/.test(styles)) styles = styles.replace(/<dxfs\b[^>]*>/, `<dxfs count="${total}">`).replace('</dxfs>', add.join('') + '</dxfs>')
    else if (/<tableStyles\b/.test(styles)) styles = styles.replace(/<tableStyles\b/, `<dxfs count="${total}">${add.join('')}</dxfs><tableStyles`)
    else styles = styles.replace('</styleSheet>', `<dxfs count="${total}">${add.join('')}</dxfs></styleSheet>`)
    zip.file('xl/styles.xml', styles)
  }

  let chartNo = 0
  let drawingNo = 0
  let pivotNo = 0
  const caches: string[] = []
  for (let i = 0; i < metas.length; i++) {
    const meta = metas[i]
    const path = sheetPaths[i]
    if (!path || !zip.file(path)) continue
    let xml = await zip.file(path)!.async('string')
    // гистограмма в формате Excel 2007 — без пустой ссылки на x14-расширение
    xml = xml.replace(/<extLst><ext uri="\{B025F937-C7B1-47D3-B67F-A62EFF666E3E\}"[^>]*><x14:id\s*\/><\/ext><\/extLst>/g, '')
    if (meta.dataBars.length) xml = dataBarExt(xml, meta.dataBars, i)
    if (meta.sparklines.length) xml = appendSheetExt(xml, sparklineExt(meta.sparklines, meta.sheetName))
    for (const a of meta.dynamic) {
      xml = xml.replace(new RegExp(`<c r="${a}"(?![^>]*\\scm=)`), `<c r="${a}" cm="1"`)
    }
    if (meta.filters.length) {
      const cols = meta.filters.map(({colId, filter: f}) =>
        filterColumnXml(colId, f, f.color ? colorDxf.get(`${f.color.kind}:${f.color.color}`) : undefined)).join('')
      xml = xml.replace(/<autoFilter ref="([^"]+)"\s*\/>/, `<autoFilter ref="$1">${cols}</autoFilter>`)
    }
    if (meta.charts.length) {
      drawingNo++
      const dir = path.slice(0, path.lastIndexOf('/'))
      const file = path.slice(path.lastIndexOf('/') + 1)
      const relsPath = `${dir}/_rels/${file}.rels`
      let rels = zip.file(relsPath) ? await zip.file(relsPath)!.async('string') : null
      const rid = freeRid(rels, 'rIdDr')
      rels = addRel(rels, rid, REL_DRAWING, `../drawings/drawing${drawingNo}.xml`)
      zip.file(relsPath, rels)
      const tag = `<drawing r:id="${rid}"/>`
      // <drawing> — после pageMargins/pageSetup/headerFooter и до legacyDrawing и прочего
      // (ищем только среди элементов верхнего уровня после pageMargins)
      const from = Math.max(0, xml.indexOf('<pageMargins'))
      const before = /<(legacyDrawing|legacyDrawingHF|picture|oleObjects|controls|webPublishItems|tableParts|extLst)\b/.exec(xml.slice(from))
      xml = before
        ? xml.slice(0, from + before.index) + tag + xml.slice(from + before.index)
        : xml.replace('</worksheet>', tag + '</worksheet>')
      if (!/xmlns:r=/.test(xml.slice(0, 600))) {
        xml = xml.replace('<worksheet ', '<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ')
      }
      let drawingRels: string | null = null
      meta.charts.forEach((ch, k) => {
        chartNo++
        zip.file(`xl/charts/chart${chartNo}.xml`, chartXml(ch))
        types = addOverride(types, `/xl/charts/chart${chartNo}.xml`, 'application/vnd.openxmlformats-officedocument.drawingml.chart+xml')
        drawingRels = addRel(drawingRels, `rId${k + 1}`, REL_CHART, `../charts/chart${chartNo}.xml`)
      })
      zip.file(`xl/drawings/drawing${drawingNo}.xml`, drawingXml(meta.charts, meta.colSize, meta.rowSize))
      zip.file(`xl/drawings/_rels/drawing${drawingNo}.xml.rels`, drawingRels!)
      types = addOverride(types, `/xl/drawings/drawing${drawingNo}.xml`, 'application/vnd.openxmlformats-officedocument.drawing+xml')
    }
    if (meta.pivots.length) {
      const dir = path.slice(0, path.lastIndexOf('/'))
      const file = path.slice(path.lastIndexOf('/') + 1)
      const relsPath = `${dir}/_rels/${file}.rels`
      let rels = zip.file(relsPath) ? await zip.file(relsPath)!.async('string') : null
      for (const pv of meta.pivots) {
        pivotNo++
        const cacheId = pivotNo
        zip.file(`xl/pivotCache/pivotCacheDefinition${pivotNo}.xml`, pivotCacheXml(pv.pivot, pv.sourceSheet, pv.fields))
        types = addOverride(types, `/xl/pivotCache/pivotCacheDefinition${pivotNo}.xml`, 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotCacheDefinition+xml')
        const rid = freeRid(wbRels, 'rIdPc')
        wbRels = addRel(wbRels, rid, 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition', `pivotCache/pivotCacheDefinition${pivotNo}.xml`)
        caches.push(`<pivotCache cacheId="${cacheId}" r:id="${rid}"/>`)
        zip.file(`xl/pivotTables/pivotTable${pivotNo}.xml`, pivotTableXml(pv.pivot, cacheId, pv.fields, (_agg, _f) => pv.captions[pv.pivot.values.findIndex(v => v.agg === _agg && pv.fields[v.field]?.name === _f)] || `${_agg} ${_f}`))
        zip.file(`xl/pivotTables/_rels/pivotTable${pivotNo}.xml.rels`, addRel(null, 'rId1',
            'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotCacheDefinition', `../pivotCache/pivotCacheDefinition${pivotNo}.xml`))
        types = addOverride(types, `/xl/pivotTables/pivotTable${pivotNo}.xml`, 'application/vnd.openxmlformats-officedocument.spreadsheetml.pivotTable+xml')
        rels = addRel(rels, freeRid(rels, 'rIdPt'), 'http://schemas.openxmlformats.org/officeDocument/2006/relationships/pivotTable', `../pivotTables/pivotTable${pivotNo}.xml`)
      }
      zip.file(relsPath, rels!)
    }
    zip.file(path, xml)
  }
  if (caches.length) {
    // pivotCaches — после calcPr (порядок элементов workbook важен)
    const block = `<pivotCaches>${caches.join('')}</pivotCaches>`
    if (/<calcPr\b[^>]*\/>/.test(wbXml)) wbXml = wbXml.replace(/(<calcPr\b[^>]*\/>)/, `$1${block}`)
    else if (/<\/calcPr>/.test(wbXml)) wbXml = wbXml.replace('</calcPr>', '</calcPr>' + block)
    else wbXml = wbXml.replace(/(<extLst>[\s\S]*<\/extLst>)?\s*<\/workbook>/, `${block}$1</workbook>`)
    if (!/xmlns:r=/.test(wbXml.slice(0, 800))) {
      wbXml = wbXml.replace('<workbook ', '<workbook xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ')
    }
  }
  zip.file('[Content_Types].xml', types)
  zip.file('xl/workbook.xml', wbXml)
  zip.file('xl/_rels/workbook.xml.rels', wbRels)
  return zip.generateAsync({type: 'arraybuffer', compression: 'DEFLATE'})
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
  const display = new SheetDisplay(state.sheets, undefined, state.names)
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
