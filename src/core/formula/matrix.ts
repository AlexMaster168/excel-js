// Двумерное значение: литерал-массив, результат поэлементной операции или ссылка
// на диапазон листа (значения ячеек тянутся из вычислителя лениво).

import type {CellValue} from '@core/formula/values'

/** Минимальный интерфейс вычислителя, нужный матрице-ссылке. */
interface CellReader {
  cell(sheet: number, row: number, col: number): CellValue
}

/** Ссылка на прямоугольник листа. */
export interface RefInfo {
  sheet: number
  r1: number
  c1: number
  r2: number
  c2: number
}

export class Matrix {
  private constructor(
    readonly rows: number,
    readonly cols: number,
    private readonly getter: (r: number, c: number) => CellValue,
    /** Задан, если матрица — ссылка на ячейки (а не вычисленный массив). */
    readonly ref: RefInfo | null
  ) {}

  static of(data: CellValue[][]): Matrix {
    const rows = data.length
    const cols = rows ? Math.max(...data.map(r => r.length)) : 0
    return new Matrix(rows, cols, (r, c) => data[r]?.[c] ?? null, null)
  }

  static ref(ev: CellReader, sheet: number, r1: number, c1: number, r2: number, c2: number): Matrix {
    return new Matrix(r2 - r1 + 1, c2 - c1 + 1,
        (r, c) => ev.cell(sheet, r1 + r, c1 + c), {sheet, r1, c1, r2, c2})
  }

  get(r: number, c: number): CellValue {
    return this.getter(r, c)
  }

  /** Все значения построчно. */
  values(): CellValue[] {
    const out: CellValue[] = []
    for (let r = 0; r < this.rows; r++) {
      for (let c = 0; c < this.cols; c++) {
        out.push(this.getter(r, c))
      }
    }
    return out
  }

  toArray(): CellValue[][] {
    const out: CellValue[][] = []
    for (let r = 0; r < this.rows; r++) {
      const line: CellValue[] = []
      for (let c = 0; c < this.cols; c++) {
        line.push(this.getter(r, c))
      }
      out.push(line)
    }
    return out
  }

  map(f: (x: CellValue) => CellValue): Matrix {
    return Matrix.of(this.toArray().map(line => line.map(f)))
  }

  /** Подматрица (для INDEX/OFFSET/лукапов): сохраняет ссылочность. */
  sub(r: number, c: number, rows: number, cols: number): Matrix {
    if (this.ref) {
      return new Matrix(rows, cols, (rr, cc) => this.getter(r + rr, c + cc), {
        sheet: this.ref.sheet,
        r1: this.ref.r1 + r,
        c1: this.ref.c1 + c,
        r2: this.ref.r1 + r + rows - 1,
        c2: this.ref.c1 + c + cols - 1
      })
    }
    return new Matrix(rows, cols, (rr, cc) => this.getter(r + rr, c + cc), null)
  }

  row(r: number): Matrix {
    return this.sub(r, 0, 1, this.cols)
  }

  col(c: number): Matrix {
    return this.sub(0, c, this.rows, 1)
  }
}

/** Результат вычисления узла: скаляр, ошибка (как значение) или матрица. */
export type Val = CellValue | Matrix
