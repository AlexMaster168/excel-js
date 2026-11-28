// Достаёт подписи и числа из диапазона листа для построения графика.
// Ориентация выбирается автоматически: больше строк — серии по строкам,
// больше столбцов — по столбцам (как в Excel).

import type {CellRange, SheetState} from '@/redux/types'
import {evaluateCell, colToLetters} from '@core/formula'
import type {ChartData} from './render'

/** Показанный текст и значение ячейки (значение — число, если ячейка числовая). */
export type CellReader = (r: number, c: number) => {text: string; value: unknown}

/** Чтение по умолчанию — один лист, без ссылок на другие листы. */
function defaultReader(sheet: SheetState): CellReader {
  const ctx = {getRaw: (id: string) => sheet.dataState[id]}
  return (r, c) => {
    const text = String(evaluateCell(`${r}:${c}`, ctx))
    const n = Number(text.replace(/\s/g, '').replace(',', '.'))
    return {text, value: text.trim() !== '' && !isNaN(n) ? n : text}
  }
}

/** Серия графика: диапазон значений и ячейка с её названием. */
export interface ChartSeriesLayout {
  val: CellRange
  name: {r: number; c: number} | null
}

/** Где в диапазоне подписи, значения и названия серий (для экспорта в xlsx). */
export interface ChartLayout {
  /** Подписи категорий (null — номера строк/буквы столбцов). */
  cat: CellRange | null
  /** Первая серия (совместимость: однорядный график). */
  val: CellRange
  name: {r: number; c: number} | null
  /** Все серии: по столбцу (vertical) или по строке на каждую. */
  series: ChartSeriesLayout[]
  /** Серии идут вдоль строк (подписи — в столбце). */
  vertical: boolean
}

/**
 * Раскладка диапазона, как в Excel: больше строк — серии по столбцам, подписи
 * в первом столбце; больше столбцов — серии по строкам, подписи в первой строке.
 * Шапка (текст над числами) становится названиями серий.
 */
export function chartLayout(range: CellRange, read: CellReader): ChartLayout {
  const {r1, c1, r2, c2} = range
  const width = c2 - c1 + 1
  const height = r2 - r1 + 1
  const isNumeric = (r: number, c: number) => typeof read(r, c).value === 'number'
  if (height >= width) {
    const hasLabelCol = width >= 2
    const first = hasLabelCol ? c1 + 1 : c1
    // первая строка с текстом вместо числа — это шапка, в график не берём
    const skipHead = height >= 3 && !isNumeric(r1, first) && isNumeric(r1 + 1, first)
    const top = skipHead ? r1 + 1 : r1
    const series: ChartSeriesLayout[] = []
    for (let c = first; c <= c2; c++) {
      series.push({val: {r1: top, c1: c, r2, c2: c}, name: skipHead ? {r: r1, c} : null})
    }
    return {
      cat: hasLabelCol ? {r1: top, c1, r2, c2: c1} : null,
      val: series[0].val,
      name: series[0].name,
      series,
      vertical: true
    }
  }
  const hasLabelRow = height >= 2
  const first = hasLabelRow ? r1 + 1 : r1
  const skipHead = width >= 3 && !isNumeric(first, c1) && isNumeric(first, c1 + 1)
  const left = skipHead ? c1 + 1 : c1
  const series: ChartSeriesLayout[] = []
  for (let r = first; r <= r2; r++) {
    series.push({val: {r1: r, c1: left, r2: r, c2}, name: skipHead ? {r, c: c1} : null})
  }
  return {
    cat: hasLabelRow ? {r1, c1: left, r2: r1, c2} : null,
    val: series[0].val,
    name: series[0].name,
    series,
    vertical: false
  }
}

export function chartDataFromRange(
    sheet: SheetState,
    range: CellRange,
    read: CellReader = defaultReader(sheet)
): ChartData {
  const lay = chartLayout(range, read)
  const num = (r: number, c: number) => {
    const v = read(r, c).value
    return typeof v === 'number' && isFinite(v) ? v : 0
  }
  const {cat} = lay
  const labels: string[] = []
  const first = lay.series[0].val
  const n = lay.vertical ? first.r2 - first.r1 + 1 : first.c2 - first.c1 + 1
  for (let k = 0; k < n; k++) {
    const r = lay.vertical ? first.r1 + k : first.r1
    const c = lay.vertical ? first.c1 : first.c1 + k
    const label = cat
      ? read(lay.vertical ? r : cat.r1, lay.vertical ? cat.c1 : c).text
      : lay.vertical ? (sheet.rowTitles[r] || String(r + 1)) : (sheet.colTitles[c] || colToLetters(c))
    labels.push(label || (lay.vertical ? String(r + 1) : colToLetters(c)))
  }
  const series = lay.series.map((s, i) => {
    const values: number[] = []
    for (let k = 0; k < n; k++) values.push(lay.vertical ? num(s.val.r1 + k, s.val.c1) : num(s.val.r1, s.val.c1 + k))
    const name = s.name ? read(s.name.r, s.name.c).text : ''
    return {name: name || `${i + 1}`, values}
  })
  const data: ChartData = {labels, values: series[0].values}
  if (series.length > 1) data.series = series
  // подписи-числа — это X для точечной диаграммы
  if (cat) {
    const xs: number[] = []
    for (let k = 0; k < n; k++) {
      const v = read(lay.vertical ? first.r1 + k : cat.r1, lay.vertical ? cat.c1 : first.c1 + k).value
      if (typeof v !== 'number' || !isFinite(v)) break
      xs.push(v)
    }
    if (xs.length === n) data.xs = xs
  }
  return data
}
