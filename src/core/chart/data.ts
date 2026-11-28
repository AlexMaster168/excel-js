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

export function chartDataFromRange(
    sheet: SheetState,
    range: CellRange,
    read: CellReader = defaultReader(sheet)
): ChartData {
  const {r1, c1, r2, c2} = range
  const width = c2 - c1 + 1
  const height = r2 - r1 + 1
  const labels: string[] = []
  const values: number[] = []
  const isNumeric = (r: number, c: number) => typeof read(r, c).value === 'number'
  const num = (r: number, c: number) => {
    const v = read(r, c).value
    return typeof v === 'number' && isFinite(v) ? v : 0
  }

  if (height >= width) {
    // серии по строкам; подписи — первый столбец (если он не единственный)
    const hasLabelCol = width >= 2
    const valueCol = hasLabelCol ? c2 : c1
    // первая строка с текстом вместо числа — это шапка, в график не берём
    const skipHead = hasLabelCol && height >= 3 &&
      !isNumeric(r1, valueCol) && isNumeric(r1 + 1, valueCol)
    for (let r = skipHead ? r1 + 1 : r1; r <= r2; r++) {
      const label = hasLabelCol ? read(r, c1).text : (sheet.rowTitles[r] || String(r + 1))
      labels.push(label || String(r + 1))
      values.push(num(r, valueCol))
    }
  } else {
    // серии по столбцам; подписи — первая строка (если она не единственная)
    const hasLabelRow = height >= 2
    const valueRow = hasLabelRow ? r2 : r1
    const skipHead = hasLabelRow && width >= 3 &&
      !isNumeric(valueRow, c1) && isNumeric(valueRow, c1 + 1)
    for (let c = skipHead ? c1 + 1 : c1; c <= c2; c++) {
      const label = hasLabelRow ? read(r1, c).text : (sheet.colTitles[c] || colToLetters(c))
      labels.push(label || colToLetters(c))
      values.push(num(valueRow, c))
    }
  }
  return {labels, values}
}
