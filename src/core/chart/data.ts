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

/** Где в диапазоне подписи, значения и название серии (для экспорта в xlsx). */
export interface ChartLayout {
  /** Подписи категорий (null — номера строк/буквы столбцов). */
  cat: CellRange | null
  val: CellRange
  /** Ячейка-шапка с названием серии. */
  name: {r: number; c: number} | null
  /** Серия идёт вдоль строк (подписи — в столбце). */
  vertical: boolean
}

export function chartLayout(range: CellRange, read: CellReader): ChartLayout {
  const {r1, c1, r2, c2} = range
  const width = c2 - c1 + 1
  const height = r2 - r1 + 1
  const isNumeric = (r: number, c: number) => typeof read(r, c).value === 'number'
  if (height >= width) {
    // серии по строкам; подписи — первый столбец (если он не единственный)
    const hasLabelCol = width >= 2
    const valueCol = hasLabelCol ? c2 : c1
    // первая строка с текстом вместо числа — это шапка, в график не берём
    const skipHead = hasLabelCol && height >= 3 &&
      !isNumeric(r1, valueCol) && isNumeric(r1 + 1, valueCol)
    const top = skipHead ? r1 + 1 : r1
    return {
      cat: hasLabelCol ? {r1: top, c1, r2, c2: c1} : null,
      val: {r1: top, c1: valueCol, r2, c2: valueCol},
      name: skipHead ? {r: r1, c: valueCol} : null,
      vertical: true
    }
  }
  // серии по столбцам; подписи — первая строка (если она не единственная)
  const hasLabelRow = height >= 2
  const valueRow = hasLabelRow ? r2 : r1
  const skipHead = hasLabelRow && width >= 3 &&
    !isNumeric(valueRow, c1) && isNumeric(valueRow, c1 + 1)
  const left = skipHead ? c1 + 1 : c1
  return {
    cat: hasLabelRow ? {r1, c1: left, r2: r1, c2} : null,
    val: {r1: valueRow, c1: left, r2: valueRow, c2},
    name: skipHead ? {r: valueRow, c: c1} : null,
    vertical: false
  }
}

export function chartDataFromRange(
    sheet: SheetState,
    range: CellRange,
    read: CellReader = defaultReader(sheet)
): ChartData {
  const lay = chartLayout(range, read)
  const labels: string[] = []
  const values: number[] = []
  const num = (r: number, c: number) => {
    const v = read(r, c).value
    return typeof v === 'number' && isFinite(v) ? v : 0
  }
  const {val, cat} = lay
  for (let r = val.r1; r <= val.r2; r++) {
    for (let c = val.c1; c <= val.c2; c++) {
      const label = cat
        ? read(lay.vertical ? r : cat.r1, lay.vertical ? cat.c1 : c).text
        : lay.vertical ? (sheet.rowTitles[r] || String(r + 1)) : (sheet.colTitles[c] || colToLetters(c))
      labels.push(label || (lay.vertical ? String(r + 1) : colToLetters(c)))
      values.push(num(r, c))
    }
  }
  return {labels, values}
}
