// Спарклайны: крошечные графики внутри ячеек (линия, столбцы, выигрыш/проигрыш).
// Группа спарклайнов: диапазон ячеек-мест и диапазон данных; каждой ячейке
// достаётся строка или столбец данных (как в Excel).

import type {CellRange, SparklineGroup} from '@/redux/types'

/** Строка/столбец данных для каждой ячейки группы: "r:c" -> диапазон данных. */
export function sparklineCells(g: SparklineGroup): Array<{r: number; c: number; data: CellRange}> {
  const loc = g.location
  const src = g.source.range
  const cells: Array<{r: number; c: number}> = []
  for (let r = loc.r1; r <= loc.r2; r++) for (let c = loc.c1; c <= loc.c2; c++) cells.push({r, c})
  const rows = src.r2 - src.r1 + 1
  const cols = src.c2 - src.c1 + 1
  if (cells.length === 1) return [{...cells[0], data: src}]
  // по строке на ячейку, если строк данных столько же, сколько мест (иначе по столбцу)
  const byRow = rows === cells.length || (cols !== cells.length && loc.c1 === loc.c2)
  return cells.map((cell, i) => ({
    ...cell,
    data: byRow
      ? {r1: src.r1 + Math.min(i, rows - 1), c1: src.c1, r2: src.r1 + Math.min(i, rows - 1), c2: src.c2}
      : {r1: src.r1, c1: src.c1 + Math.min(i, cols - 1), r2: src.r2, c2: src.c1 + Math.min(i, cols - 1)}
  }))
}

/** Подходит ли раскладка: число мест совпадает с числом строк или столбцов данных. */
export function sparklineFits(location: CellRange, source: CellRange): boolean {
  const n = (location.r2 - location.r1 + 1) * (location.c2 - location.c1 + 1)
  const oneLine = location.r1 === location.r2 || location.c1 === location.c2
  if (!oneLine) return false
  if (n === 1) return true
  return source.r2 - source.r1 + 1 === n || source.c2 - source.c1 + 1 === n
}

const r1 = (n: number) => Math.round(n * 10) / 10

/** SVG спарклайна (растягивается на ячейку). null в values — пропуск. */
export function sparklineSvg(g: Pick<SparklineGroup, 'type' | 'color' | 'negativeColor' | 'markers' | 'highLow'>, values: Array<number | null>): string {
  const W = 100
  const H = 24
  const pad = 2
  const nums = values.filter((v): v is number => v !== null && isFinite(v))
  if (!nums.length) return ''
  const neg = g.negativeColor || '#D00000'
  const n = values.length
  let body = ''
  if (g.type === 'line') {
    const lo = Math.min(...nums)
    const hi = Math.max(...nums)
    const x = (i: number) => (n > 1 ? pad + (i * (W - 2 * pad)) / (n - 1) : W / 2)
    const y = (v: number) => (hi === lo ? H / 2 : H - pad - ((v - lo) / (hi - lo)) * (H - 2 * pad))
    // разрывы на пустых значениях
    let seg: string[] = []
    const flush = () => {
      if (seg.length > 1) body += `<polyline points="${seg.join(' ')}" fill="none" stroke="${g.color}" stroke-width="1.5" vector-effect="non-scaling-stroke" stroke-linejoin="round"/>`
      seg = []
    }
    values.forEach((v, i) => {
      if (v === null || !isFinite(v)) return flush()
      seg.push(`${r1(x(i))},${r1(y(v))}`)
    })
    flush()
    const hiI = values.indexOf(hi)
    const loI = values.indexOf(lo)
    values.forEach((v, i) => {
      if (v === null || !isFinite(v)) return
      const mark = g.highLow && (i === hiI || i === loI)
      if (g.markers || mark) {
        body += `<ellipse cx="${r1(x(i))}" cy="${r1(y(v))}" rx="1.6" ry="${mark ? 2.4 : 1.8}" fill="${mark ? neg : g.color}"/>`
      }
    })
  } else {
    const slot = (W - 2 * pad) / n
    const bw = Math.max(1, slot * 0.75)
    const winloss = g.type === 'winloss'
    const lo = winloss ? -1 : Math.min(0, ...nums)
    const hi = winloss ? 1 : Math.max(0, ...nums)
    const y = (v: number) => H - pad - ((v - lo) / (hi - lo || 1)) * (H - 2 * pad)
    const hiV = Math.max(...nums)
    const loV = Math.min(...nums)
    values.forEach((v, i) => {
      if (v === null || !isFinite(v) || (winloss && v === 0)) return
      const val = winloss ? Math.sign(v) : v
      const top = y(Math.max(0, val))
      const bottom = y(Math.min(0, val))
      const mark = g.highLow && (v === hiV || v === loV)
      const fill = v < 0 ? neg : mark ? neg : g.color
      body += `<rect x="${r1(pad + slot * i + (slot - bw) / 2)}" y="${r1(top)}" width="${r1(bw)}" height="${r1(Math.max(0.8, bottom - top))}" fill="${fill}"/>`
    })
  }
  return `<svg viewBox="0 0 ${W} ${H}" preserveAspectRatio="none" class="spark-svg">${body}</svg>`
}
