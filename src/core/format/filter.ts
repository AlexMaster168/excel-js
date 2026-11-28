// Автофильтр: уникальные показанные значения столбца и расчёт скрытых строк.

import type {SheetDisplay} from '@core/format/display'
import type {CellRange, ColumnFilter} from '@/redux/types'

export interface FilterValue {
  text: string
  count: number
  /** Ключ сортировки списка: числа по значению, текст по алфавиту. */
  num: number | null
}

/** Уникальные значения столбца col в строках данных фильтра (без шапки). */
export function columnValues(display: SheetDisplay, sheetIndex: number, range: CellRange, col: number): FilterValue[] {
  const map = new Map<string, FilterValue>()
  for (let r = range.r1 + 1; r <= range.r2; r++) {
    const d = display.cell(sheetIndex, r, col)
    const text = d.text
    const hit = map.get(text)
    if (hit) hit.count++
    else map.set(text, {text, count: 1, num: typeof d.value === 'number' ? d.value : null})
  }
  return [...map.values()].sort((a, b) => {
    if (a.text === '') return 1
    if (b.text === '') return -1
    if (a.num !== null && b.num !== null) return a.num - b.num
    if (a.num !== null) return -1
    if (b.num !== null) return 1
    return a.text.localeCompare(b.text)
  })
}

/** Строки данных, не прошедшие хотя бы один отбор по столбцу. */
export function hiddenByFilter(
    display: SheetDisplay, sheetIndex: number, range: CellRange,
    columns: Record<string, ColumnFilter>
): number[] {
  const active = Object.entries(columns)
      .map(([c, f]) => [+c, new Set(f.values)] as const)
      .filter(([c]) => c >= range.c1 && c <= range.c2)
  if (!active.length) return []
  const hidden: number[] = []
  for (let r = range.r1 + 1; r <= range.r2; r++) {
    for (const [c, allowed] of active) {
      if (!allowed.has(display.cell(sheetIndex, r, c).text)) {
        hidden.push(r)
        break
      }
    }
  }
  return hidden
}
