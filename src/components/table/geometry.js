// Геометрия оси (строки или столбцы): префиксные суммы размеров для быстрого
// перевода индекс <-> пиксели при виртуальной прокрутке.

export const HEADER_HEIGHT = 22
export const ROW_HEAD_WIDTH = 46
export const DEFAULT_COL_WIDTH = 100
export const DEFAULT_ROW_HEIGHT = 22
export const ADD_SIZE = 28

export class Axis {
  /**
   * @param {number} count число линий
   * @param {Record<string, number>} sizes явные размеры
   * @param {number} def размер по умолчанию
   */
  constructor(count, sizes, def) {
    this.count = count
    this.def = def
    this.prefix = new Float64Array(count + 1)
    for (let i = 0; i < count; i++) {
      const s = sizes[i]
      this.prefix[i + 1] = this.prefix[i] + (typeof s === 'number' ? s : def)
    }
  }

  get total() {
    return this.prefix[this.count]
  }

  /** Смещение начала линии i (для i >= count — с размером по умолчанию). */
  offset(i) {
    if (i <= 0) return 0
    if (i <= this.count) return this.prefix[i]
    return this.prefix[this.count] + (i - this.count) * this.def
  }

  size(i) {
    if (i < 0) return 0
    if (i < this.count) return this.prefix[i + 1] - this.prefix[i]
    return this.def
  }

  /** Индекс линии, в которой лежит пиксель px (бинарный поиск). */
  indexAt(px) {
    if (px <= 0) return 0
    if (px >= this.total) return Math.max(0, this.count - 1)
    let lo = 0
    let hi = this.count - 1
    while (lo < hi) {
      const mid = (lo + hi + 1) >> 1
      if (this.prefix[mid] <= px) lo = mid
      else hi = mid - 1
    }
    return lo
  }

  /** Сумма размеров диапазона [a..b]. */
  span(a, b) {
    return this.offset(b + 1) - this.offset(a)
  }
}

/** Размеры с учётом скрытых линий (скрытая — нулевой ширины/высоты). */
function withHidden(sizes, hidden) {
  if (!hidden) return sizes || {}
  const out = {...(sizes || {})}
  for (const k of Object.keys(hidden)) out[k] = 0
  return out
}

/** Геометрия листа: оси строк и столбцов. */
export function sheetGeometry(sheet) {
  const colDef = sheet.defaultColWidth || DEFAULT_COL_WIDTH
  const rowDef = sheet.defaultRowHeight || DEFAULT_ROW_HEIGHT
  return {
    rows: new Axis(sheet.rowsCount, withHidden(sheet.rowState, sheet.hiddenRows), rowDef),
    cols: new Axis(sheet.colsCount, withHidden(sheet.colState, sheet.hiddenCols), colDef)
  }
}
