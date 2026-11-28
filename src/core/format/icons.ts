// Наборы значков условного форматирования (имена как в OOXML: 3Arrows, 4Rating…).
// Значки рисуются своими SVG 16x16; порядок в наборе — от худшего к лучшему,
// как в файле Excel (значок 0 — для самых маленьких значений).

export type IconSetName =
  | '3Arrows' | '3ArrowsGray' | '3Flags' | '3TrafficLights1' | '3Signs' | '3Symbols' | '3Symbols2'
  | '4Arrows' | '4ArrowsGray' | '4TrafficLights' | '4Rating'
  | '5Arrows' | '5ArrowsGray' | '5Quarters' | '5Rating'

const RED = '#E5262B'
const YELLOW = '#F2B800'
const GREEN = '#26A65B'
const GRAY = '#7F7F7F'
const BLUE = '#2E75B6'
const BLACK = '#404040'

type Icon = string

const arrow = (color: string, angle: number): Icon =>
  `<path transform="rotate(${angle} 8 8)" d="M8 1.5 14 8h-3.6v6.5H5.6V8H2z" fill="${color}"/>`
const circle = (color: string): Icon => `<circle cx="8" cy="8" r="6.2" fill="${color}"/>`
const flag = (color: string): Icon =>
  `<path d="M3 1.5h1.4v13H3z" fill="${BLACK}"/><path d="M4.4 2h9l-2.6 3.5 2.6 3.5h-9z" fill="${color}"/>`
const diamond = (color: string): Icon => `<path d="M8 1.5 14.5 8 8 14.5 1.5 8z" fill="${color}"/>`
const triangle = (color: string): Icon => `<path d="M8 2 14.8 14H1.2z" fill="${color}"/>`
const cross = (inCircle: boolean): Icon => (inCircle ? circle(RED) : '') +
  `<path d="M5 5l6 6M11 5l-6 6" stroke="${inCircle ? '#fff' : RED}" stroke-width="${inCircle ? 2 : 2.6}" stroke-linecap="round"/>`
const bang = (inCircle: boolean): Icon => (inCircle ? circle(YELLOW) : '') +
  `<path d="M8 3.8v5" stroke="${inCircle ? '#fff' : YELLOW}" stroke-width="${inCircle ? 2 : 2.8}" stroke-linecap="round"/>` +
  `<circle cx="8" cy="11.8" r="${inCircle ? 1.1 : 1.5}" fill="${inCircle ? '#fff' : YELLOW}"/>`
const check = (inCircle: boolean): Icon => (inCircle ? circle(GREEN) : '') +
  `<path d="M4.5 8.3l2.4 2.4 4.7-5" fill="none" stroke="${inCircle ? '#fff' : GREEN}" stroke-width="${inCircle ? 2 : 2.6}" stroke-linecap="round" stroke-linejoin="round"/>`
/** «Уровень сигнала»: n закрашенных столбиков из total. */
const rating = (n: number, total: number): Icon => {
  let out = ''
  const w = 12 / total
  for (let i = 0; i < total; i++) {
    const h = 3 + (10 * (i + 1)) / total
    out += `<rect x="${(2 + i * w).toFixed(2)}" y="${(14 - h).toFixed(2)}" width="${(w - 0.8).toFixed(2)}" height="${h.toFixed(2)}" fill="${i < n ? BLUE : '#D0D7E2'}"/>`
  }
  return out
}
/** Круг, заполненный на q четвертей. */
const quarter = (q: number): Icon => {
  const ring = `<circle cx="8" cy="8" r="6" fill="#fff" stroke="${BLACK}" stroke-width="1.2"/>`
  if (q === 0) return ring
  if (q === 4) return `<circle cx="8" cy="8" r="6" fill="${BLACK}"/>`
  const a = (q / 4) * 2 * Math.PI
  const x = (8 + 6 * Math.sin(a)).toFixed(2)
  const y = (8 - 6 * Math.cos(a)).toFixed(2)
  return ring + `<path d="M8 8V2A6 6 0 ${q > 2 ? 1 : 0} 1 ${x} ${y}z" fill="${BLACK}"/>`
}

export const ICON_SETS: Record<IconSetName, Icon[]> = {
  '3Arrows': [arrow(RED, 180), arrow(YELLOW, 90), arrow(GREEN, 0)],
  '3ArrowsGray': [arrow(GRAY, 180), arrow(GRAY, 90), arrow(GRAY, 0)],
  '3Flags': [flag(RED), flag(YELLOW), flag(GREEN)],
  '3TrafficLights1': [circle(RED), circle(YELLOW), circle(GREEN)],
  '3Signs': [diamond(RED), triangle(YELLOW), circle(GREEN)],
  '3Symbols': [cross(true), bang(true), check(true)],
  '3Symbols2': [cross(false), bang(false), check(false)],
  '4Arrows': [arrow(RED, 180), arrow(YELLOW, 135), arrow(YELLOW, 45), arrow(GREEN, 0)],
  '4ArrowsGray': [arrow(GRAY, 180), arrow(GRAY, 135), arrow(GRAY, 45), arrow(GRAY, 0)],
  '4TrafficLights': [circle(BLACK), circle(RED), circle(YELLOW), circle(GREEN)],
  '4Rating': [rating(1, 4), rating(2, 4), rating(3, 4), rating(4, 4)],
  '5Arrows': [arrow(RED, 180), arrow(YELLOW, 135), arrow(YELLOW, 90), arrow(YELLOW, 45), arrow(GREEN, 0)],
  '5ArrowsGray': [arrow(GRAY, 180), arrow(GRAY, 135), arrow(GRAY, 90), arrow(GRAY, 45), arrow(GRAY, 0)],
  '5Quarters': [quarter(0), quarter(1), quarter(2), quarter(3), quarter(4)],
  '5Rating': [rating(0, 4), rating(1, 4), rating(2, 4), rating(3, 4), rating(4, 4)]
}

export const ICON_SET_NAMES = Object.keys(ICON_SETS) as IconSetName[]

export function isIconSet(name: string): name is IconSetName {
  return name in ICON_SETS
}

/** Пороги по умолчанию (проценты диапазона), как в Excel: 33/67, 25/50/75, 20/40/60/80. */
export function defaultThresholds(count: number): number[] {
  return Array.from({length: count - 1}, (_, i) => Math.round(((i + 1) * 100) / count))
}

/** SVG значка index из набора. */
export function iconSvg(set: IconSetName, index: number, size = 16): string {
  const icons = ICON_SETS[set]
  const body = icons[Math.max(0, Math.min(icons.length - 1, index))]
  return `<svg width="${size}" height="${size}" viewBox="0 0 16 16" aria-hidden="true">${body}</svg>`
}
