// Рендер графиков в SVG-строку без внешних зависимостей.
// Чистые функции: на входе подписи + серии чисел, на выходе разметка <svg>.
// Шкала честная: отрицательные значения уходят ниже нуля, деления «круглые».

import type {ChartStack, ChartType} from '@/redux/types'

export interface ChartData {
  labels: string[]
  /** Значения первой серии (для круговой — единственной). */
  values: number[]
  /** Все серии, если их больше одной. */
  series?: Array<{name: string; values: number[]}>
  /** Числовые X (подписи-числа) — для точечной диаграммы. */
  xs?: number[]
}

export interface ChartOptions {
  /** Индексы серий на вспомогательной (правой) оси. */
  secondary?: number[]
  /** Накопление (гистограмма, линейчатая, с областями): stacked — суммы, percent — доли 100 %. */
  stack?: ChartStack
  /** Текст для пустой круговой диаграммы. */
  empty?: string
}

const PALETTE = [
  '#3c74ff', '#ff6b6b', '#51cf66', '#ffd43b', '#845ef7',
  '#22b8cf', '#ff922b', '#f06595', '#94d82d', '#5c7cfa'
]

const W = 360
const H = 220
const PAD = {top: 16, right: 14, bottom: 26, left: 40}

type Series = {name: string; values: number[]}
type Box = {x: number; y: number; w: number; h: number}

/** Округление до 2 знаков без хвостов вида .00. */
function r2(n: number): number {
  return Math.round(n * 100) / 100
}

function escapeText(s: string): string {
  return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
}

/** Короткая подпись значения для осей. */
function fmt(n: number): string {
  if (!isFinite(n)) return '0'
  if (Object.is(n, -0)) n = 0
  const a = Math.abs(n)
  if (a >= 1e6) return r2(n / 1e6) + 'M'
  if (a >= 1000) return r2(n / 1000) + 'k'
  return String(r2(n))
}

const color = (i: number) => PALETTE[i % PALETTE.length]

function seriesOf(data: ChartData): Series[] {
  return data.series && data.series.length > 1 ? data.series : [{name: '', values: data.values}]
}

/** «Круглая» шкала: границы и шаг делений, ноль внутри, если withZero. */
export function niceScale(min: number, max: number, withZero = true): {lo: number; hi: number; step: number} {
  if (withZero) {
    min = Math.min(0, min)
    max = Math.max(0, max)
  }
  if (!isFinite(min) || !isFinite(max)) return {lo: 0, hi: 1, step: 1}
  if (max === min) {
    if (max === 0) return {lo: 0, hi: 1, step: 0.25}
    const d = Math.abs(max) * 0.5
    min -= d
    max += d
  }
  const raw = (max - min) / 4
  const mag = Math.pow(10, Math.floor(Math.log10(raw)))
  const f = raw / mag
  const step = (f <= 1 ? 1 : f <= 2 ? 2 : f <= 2.5 ? 2.5 : f <= 5 ? 5 : 10) * mag
  return {lo: Math.floor(min / step + 1e-9) * step, hi: Math.ceil(max / step - 1e-9) * step, step}
}

function plotBox(legend: boolean, right: boolean): Box {
  const top = PAD.top + (legend ? 8 : 0)
  const rightPad = PAD.right + (right ? 26 : 0)
  return {x: PAD.left, y: top, w: W - PAD.left - rightPad, h: H - top - PAD.bottom}
}

/** Легенда сверху для нескольких серий. */
function legend(series: Series[], secondary: Set<number>): string {
  let x = PAD.left
  return series.map((s, i) => {
    const name = s.name + (secondary.has(i) ? ' ↗' : '')
    const label = name.length > 14 ? name.slice(0, 13) + '…' : name
    const out = `<rect x="${x}" y="4" width="8" height="8" rx="1" fill="${color(i)}"/>` +
      `<text x="${x + 11}" y="11.5" font-size="9" fill="#495057">${escapeText(label)}</text>`
    x += 20 + label.length * 5
    return out
  }).join('')
}

const pctFmt = (n: number) => `${Math.round(n * 100)}%`

/**
 * Накопленные отрезки: seg[k][j] = [низ, верх] серии k в категории j. Положительные
 * копятся вверх, отрицательные вниз; percent — доли от суммы модулей категории.
 */
export function stackSegments(series: Series[], n: number, percent: boolean): Array<Array<[number, number]>> {
  const out = series.map(() => [] as Array<[number, number]>)
  for (let j = 0; j < n; j++) {
    const total = percent ? series.reduce((a, s) => a + Math.abs(isFinite(s.values[j]) ? s.values[j] : 0), 0) || 1 : 1
    let pos = 0
    let neg = 0
    series.forEach((s, k) => {
      const v = (isFinite(s.values[j]) ? s.values[j] : 0) / total
      if (v >= 0) {
        out[k][j] = [pos, pos + v]
        pos += v
      } else {
        out[k][j] = [neg + v, neg]
        neg += v
      }
    })
  }
  return out
}

const segMin = (segs: Array<Array<[number, number]>>) => Math.min(0, ...segs.flat().map(x => x[0]))
const segMax = (segs: Array<Array<[number, number]>>) => Math.max(0, ...segs.flat().map(x => x[1]))

/** Ось Y: линии сетки, подписи делений, линия нуля. side: left|right. */
function yAxis(box: Box, sc: {lo: number; hi: number; step: number}, side: 'left' | 'right', label: (n: number) => string = fmt): string {
  const y = (v: number) => box.y + box.h - ((v - sc.lo) / (sc.hi - sc.lo)) * box.h
  let out = ''
  for (let v = sc.lo, k = 0; v <= sc.hi + sc.step / 2 && k < 20; v += sc.step, k++) {
    const yy = r2(y(v))
    if (side === 'left') {
      out += `<line x1="${box.x}" y1="${yy}" x2="${box.x + box.w}" y2="${yy}" stroke="${Math.abs(v) < sc.step / 1e6 ? '#adb5bd' : '#f1f3f5'}" stroke-width="1"/>`
      out += `<text x="${box.x - 4}" y="${r2(yy + 3)}" text-anchor="end" font-size="9" fill="#868e96">${escapeText(label(v))}</text>`
    } else {
      out += `<text x="${box.x + box.w + 4}" y="${r2(yy + 3)}" text-anchor="start" font-size="9" fill="#868e96">${escapeText(label(v))}</text>`
    }
  }
  if (side === 'left') {
    out += `<line x1="${box.x}" y1="${box.y}" x2="${box.x}" y2="${box.y + box.h}" stroke="#ced4da" stroke-width="1"/>`
  } else {
    out += `<line x1="${box.x + box.w}" y1="${box.y}" x2="${box.x + box.w}" y2="${box.y + box.h}" stroke="#ced4da" stroke-width="1"/>`
  }
  return out
}

function xLabels(box: Box, labels: string[], step: number, offset: number): string {
  // показываем не больше ~8 подписей, чтобы не слипались
  const skip = Math.ceil(labels.length / 8)
  const maxLen = Math.max(4, Math.floor(step * skip / 5.5))
  return labels.map((label, i) => {
    if (i % skip !== 0) return ''
    const x = box.x + offset + step * i
    const text = escapeText(label.length > maxLen ? label.slice(0, maxLen - 1) + '…' : label)
    return `<text x="${r2(x)}" y="${box.y + box.h + 14}" text-anchor="middle" font-size="9" fill="#868e96">${text}</text>`
  }).join('')
}

const minOf = (ss: Series[]) => Math.min(...ss.flatMap(s => s.values.filter(isFinite)))
const maxOf = (ss: Series[]) => Math.max(...ss.flatMap(s => s.values.filter(isFinite)))

/** Гистограмма, график и диаграмма с областями (с вспомогательной осью). */
function renderCartesian(type: 'bar' | 'line' | 'area', data: ChartData, opts: ChartOptions): string {
  const series = seriesOf(data)
  const multi = series.length > 1
  const sec = new Set((multi ? opts.secondary || [] : []).filter(i => i >= 0 && i < series.length && series.length > 1))
  // все серии на правой оси — это просто правая ось без левой; оставляем одну слева
  if (sec.size === series.length) sec.delete(0)
  const primary = series.filter((_, i) => !sec.has(i))
  const second = series.filter((_, i) => sec.has(i))
  const box = plotBox(multi, sec.size > 0)
  const n = data.values.length || 1
  // накопление: столбцы основной оси (у гистограммы) или все области основной оси
  const stack = multi && (type === 'bar' || type === 'area') ? opts.stack : undefined
  const percent = stack === 'percent'
  const stackIdx = stack ? series.map((_, i) => i).filter(i => !sec.has(i)) : []
  const segs = stack ? stackSegments(stackIdx.map(i => series[i]), n, percent) : []
  const sc = stack
    ? percent ? niceScale(segMin(segs) < -1e-9 ? -1 : 0, 1) : niceScale(segMin(segs), segMax(segs))
    : niceScale(minOf(primary), maxOf(primary))
  const sc2 = sec.size ? niceScale(minOf(second), maxOf(second)) : sc
  const yOf = (s: typeof sc) => (v: number) => box.y + box.h - ((v - s.lo) / (s.hi - s.lo)) * box.h
  const y1 = yOf(sc)
  const y2 = yOf(sc2)
  const slot = box.w / n
  let body = ''
  // столбцы: только серии основной оси (на вспомогательной гистограмма рисуется линией — комбинированная)
  const barSeries = type === 'bar' ? series.map((s, i) => ({s, i})).filter(x => !sec.has(x.i)) : []
  if (barSeries.length && stack) {
    const barW = Math.max(2, slot * 0.6)
    barSeries.forEach(({s, i}, k) => {
      s.values.forEach((v, j) => {
        const [lo, hi] = segs[k][j]
        const x = box.x + slot * j + (slot - barW) / 2
        const shown = percent ? ` (${pctFmt(hi - lo)})` : ''
        body += `<rect x="${r2(x)}" y="${r2(y1(hi))}" width="${r2(barW)}" height="${r2(Math.max(0, y1(lo) - y1(hi)))}" fill="${color(i)}">` +
          `<title>${escapeText(`${s.name}, ${data.labels[j] || ''}`)}: ${isFinite(v) ? v : 0}${shown}</title></rect>`
      })
    })
  } else if (barSeries.length) {
    const groupW = Math.max(2, slot * (barSeries.length > 1 ? 0.8 : 0.7))
    const barW = Math.max(1, groupW / barSeries.length)
    barSeries.forEach(({s, i}, k) => {
      s.values.forEach((v, j) => {
        const val = isFinite(v) ? v : 0
        const top = y1(Math.max(0, val))
        const bottom = y1(Math.min(0, val))
        const x = box.x + slot * j + (slot - groupW) / 2 + barW * k
        const fill = multi ? color(i) : val < 0 ? '#ff6b6b' : color(j)
        const name = multi ? `${s.name}, ` : ''
        body += `<rect x="${r2(x)}" y="${r2(top)}" width="${r2(Math.max(1, barW - (barSeries.length > 1 ? 1 : 0)))}" ` +
          `height="${r2(bottom - top)}" fill="${fill}" rx="2"><title>${escapeText(name + (data.labels[j] || ''))}: ${val}</title></rect>`
      })
    })
  }
  // линии и области
  const lineStep = type === 'bar' ? slot : n > 1 ? box.w / (n - 1) : 0
  const lineOffset = type === 'bar' ? slot / 2 : n > 1 ? 0 : box.w / 2
  // накопленные области — каждая между своим низом и верхом
  if (type === 'area' && stack) {
    const X = (j: number) => box.x + lineOffset + lineStep * j
    stackIdx.forEach((i, k) => {
      const edge = (sg: [number, number], up: boolean) => (sg[1] > 0 || sg[0] === 0) === up ? sg[1] : sg[0]
      const top = segs[k].map((sg, j) => `${r2(X(j))},${r2(y1(edge(sg, true)))}`)
      const bottom = segs[k].map((sg, j) => `${r2(X(j))},${r2(y1(edge(sg, false)))}`).reverse()
      body += `<polygon points="${[...top, ...bottom].join(' ')}" fill="${color(i)}" fill-opacity="0.75" stroke="${color(i)}" stroke-width="1">` +
        `<title>${escapeText(series[i].name)}</title></polygon>`
    })
  }
  series.forEach((s, i) => {
    if (type === 'bar' && !sec.has(i)) return
    if (type === 'area' && stack && !sec.has(i)) return
    const y = sec.has(i) ? y2 : y1
    const pts = s.values.map((v, j) => ({x: box.x + lineOffset + lineStep * j, y: y(isFinite(v) ? v : 0), v, j}))
    const poly = pts.map(p => `${r2(p.x)},${r2(p.y)}`).join(' ')
    const c = color(multi ? i : 0)
    if (type === 'area' && pts.length) {
      const base = r2(y(Math.max(sc.lo, Math.min(0, sc.hi))))
      body += `<polygon points="${r2(pts[0].x)},${base} ${poly} ${r2(pts[pts.length - 1].x)},${base}" fill="${c}" fill-opacity="0.35" stroke="none"/>`
    }
    const name = multi ? `${s.name}, ` : ''
    body += `<polyline points="${poly}" fill="none" stroke="${c}" stroke-width="2" stroke-linejoin="round"${sec.has(i) && type !== 'bar' ? ' stroke-dasharray="5 3"' : ''}/>`
    if (type !== 'area') {
      body += pts.map(p => `<circle cx="${r2(p.x)}" cy="${r2(p.y)}" r="3" fill="${c}"><title>${escapeText(name + (data.labels[p.j] || ''))}: ${p.v}</title></circle>`).join('')
    }
  })
  return (multi ? legend(series, sec) : '') + yAxis(box, sc, 'left', percent ? pctFmt : fmt) + (sec.size ? yAxis(box, sc2, 'right') : '') +
    body + xLabels(box, data.labels, type === 'bar' ? slot : lineStep || slot, lineOffset)
}

/** Линейчатая: категории по вертикали (первая — внизу, как в Excel), значения по горизонтали. */
function renderHBar(data: ChartData, opts: ChartOptions): string {
  const series = seriesOf(data)
  const multi = series.length > 1
  const n = data.values.length || 1
  const stack = multi ? opts.stack : undefined
  const percent = stack === 'percent'
  const segs = stack ? stackSegments(series, n, percent) : []
  const sc = stack
    ? percent ? niceScale(segMin(segs) < -1e-9 ? -1 : 0, 1) : niceScale(segMin(segs), segMax(segs))
    : niceScale(minOf(series), maxOf(series))
  const longest = Math.max(1, ...data.labels.map(l => Math.min(14, l.length)))
  const top = PAD.top + (multi ? 8 : 0)
  const left = Math.min(90, 10 + longest * 5.2)
  const box: Box = {x: left, y: top, w: W - left - PAD.right - 4, h: H - top - PAD.bottom}
  const X = (v: number) => box.x + ((v - sc.lo) / (sc.hi - sc.lo)) * box.w
  const slot = box.h / n
  const label = percent ? pctFmt : fmt
  let out = ''
  for (let v = sc.lo, k = 0; v <= sc.hi + sc.step / 2 && k < 20; v += sc.step, k++) {
    const xx = r2(X(v))
    out += `<line x1="${xx}" y1="${box.y}" x2="${xx}" y2="${box.y + box.h}" stroke="${Math.abs(v) < sc.step / 1e6 ? '#adb5bd' : '#f1f3f5'}" stroke-width="1"/>`
    out += `<text x="${xx}" y="${box.y + box.h + 14}" text-anchor="middle" font-size="9" fill="#868e96">${escapeText(label(v))}</text>`
  }
  out += `<line x1="${box.x}" y1="${box.y + box.h}" x2="${box.x + box.w}" y2="${box.y + box.h}" stroke="#ced4da" stroke-width="1"/>`
  const rowY = (j: number) => box.y + box.h - slot * (j + 1)
  const skip = Math.ceil(n / 12)
  data.labels.forEach((l, j) => {
    if (j % skip) return
    const text = escapeText(l.length > 14 ? l.slice(0, 13) + '…' : l)
    out += `<text x="${r2(box.x - 4)}" y="${r2(rowY(j) + slot / 2 + 3)}" text-anchor="end" font-size="9" fill="#868e96">${text}</text>`
  })
  const groupH = Math.max(2, slot * (multi && !stack ? 0.8 : 0.6))
  const barH = stack ? groupH : Math.max(1, groupH / series.length)
  series.forEach((s, k) => {
    s.values.forEach((v, j) => {
      const val = isFinite(v) ? v : 0
      const [lo, hi] = stack ? segs[k][j] : [Math.min(0, val), Math.max(0, val)]
      const y = rowY(j) + (slot - groupH) / 2 + (stack ? 0 : barH * (series.length - 1 - k))
      const fill = multi ? color(k) : val < 0 ? '#ff6b6b' : color(j)
      const name = multi ? `${s.name}, ` : ''
      out += `<rect x="${r2(X(lo))}" y="${r2(y)}" width="${r2(Math.max(0, X(hi) - X(lo)))}" height="${r2(Math.max(1, barH - (multi && !stack ? 1 : 0)))}" ` +
        `fill="${fill}" rx="${stack ? 0 : 2}"><title>${escapeText(name + (data.labels[j] || ''))}: ${val}${percent ? ` (${pctFmt(hi - lo)})` : ''}</title></rect>`
    })
  })
  return (multi ? legend(series, new Set()) : '') + out
}

/** Точечная: X — числа из подписей (или номера), по серии точек на столбец. */
function renderScatter(data: ChartData): string {
  const series = seriesOf(data)
  const multi = series.length > 1
  const xs = data.xs && data.xs.length === data.values.length ? data.xs : data.values.map((_, i) => i + 1)
  const box = plotBox(multi, false)
  const sy = niceScale(minOf(series), maxOf(series), false)
  const sx = niceScale(Math.min(...xs), Math.max(...xs), false)
  const X = (v: number) => box.x + ((v - sx.lo) / (sx.hi - sx.lo)) * box.w
  const Y = (v: number) => box.y + box.h - ((v - sy.lo) / (sy.hi - sy.lo)) * box.h
  let ticks = ''
  for (let v = sx.lo, k = 0; v <= sx.hi + sx.step / 2 && k < 20; v += sx.step, k++) {
    ticks += `<text x="${r2(X(v))}" y="${box.y + box.h + 14}" text-anchor="middle" font-size="9" fill="#868e96">${escapeText(fmt(v))}</text>`
  }
  const dots = series.map((s, i) => s.values.map((v, j) => isFinite(v) && isFinite(xs[j])
    ? `<circle cx="${r2(X(xs[j]))}" cy="${r2(Y(v))}" r="3.5" fill="${color(multi ? i : 0)}"><title>${escapeText((multi ? s.name + ', ' : '') + fmt(xs[j]))}: ${v}</title></circle>`
    : '').join('')).join('')
  return (multi ? legend(series, new Set()) : '') + yAxis(box, sy, 'left') +
    `<line x1="${box.x}" y1="${box.y + box.h}" x2="${box.x + box.w}" y2="${box.y + box.h}" stroke="#ced4da" stroke-width="1"/>` +
    ticks + dots
}

function arcPath(cx: number, cy: number, rad: number, a0: number, a1: number, inner: number): string {
  const p = (r: number, a: number) => `${r2(cx + r * Math.cos(a))},${r2(cy + r * Math.sin(a))}`
  const large = a1 - a0 > Math.PI ? 1 : 0
  if (!inner) return `M${r2(cx)},${r2(cy)} L${p(rad, a0)} A${rad},${rad} 0 ${large} 1 ${p(rad, a1)} Z`
  return `M${p(rad, a0)} A${rad},${rad} 0 ${large} 1 ${p(rad, a1)} L${p(inner, a1)} A${inner},${inner} 0 ${large} 0 ${p(inner, a0)} Z`
}

function renderPie(data: ChartData, doughnut: boolean, empty: string): string {
  const cx = W / 2
  const cy = H / 2
  const rad = Math.min(W, H) / 2 - 24
  const inner = doughnut ? rad * 0.55 : 0
  // круговая не умеет отрицательные — как в Excel, берётся модуль
  const vals = data.values.map(v => (isFinite(v) ? Math.abs(v) : 0))
  const total = vals.reduce((a, b) => a + b, 0)
  if (total <= 0) {
    return `<text x="${cx}" y="${cy}" text-anchor="middle" font-size="11" fill="#868e96">${escapeText(empty)}</text>`
  }
  const nonZero = vals.filter(v => v > 0).length
  if (nonZero === 1) {
    const idx = vals.findIndex(v => v > 0)
    return `<circle cx="${cx}" cy="${cy}" r="${rad}" fill="${color(idx)}"/>` +
      (doughnut ? `<circle cx="${cx}" cy="${cy}" r="${r2(inner)}" fill="#fff"/>` : '')
  }
  let angle = -Math.PI / 2
  return vals.map((v, i) => {
    if (v <= 0) return ''
    const sweep = (v / total) * Math.PI * 2
    const path = arcPath(cx, cy, rad, angle, angle + sweep, inner)
    angle += sweep
    const pct = Math.round((v / total) * 100)
    return `<path d="${path}" fill="${color(i)}" stroke="#fff" stroke-width="1">` +
      `<title>${escapeText(data.labels[i] || '')}: ${data.values[i]} (${pct}%)</title></path>`
  }).join('')
}

/** Главная точка входа: SVG-строка для графика заданного типа. */
export function renderChartSvg(type: ChartType, data: ChartData, opts: ChartOptions = {}): string {
  let body: string
  if (type === 'pie' || type === 'doughnut') body = renderPie(data, type === 'doughnut', opts.empty ?? 'нет данных')
  else if (type === 'scatter') body = renderScatter(data)
  else if (type === 'hbar') body = renderHBar(data, opts)
  else body = renderCartesian(type === 'line' || type === 'area' ? type : 'bar', data, opts)
  return `<svg viewBox="0 0 ${W} ${H}" width="100%"
    preserveAspectRatio="xMidYMid meet"
    xmlns="http://www.w3.org/2000/svg" class="chart-svg">${body}</svg>`
}
