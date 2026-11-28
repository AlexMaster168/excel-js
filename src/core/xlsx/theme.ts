// Цвета xlsx: темы (theme + tint), индексированная палитра и argb -> CSS.

/** Цвет в том виде, в каком его отдаёт ExcelJS. */
export interface XlsxColor {
  argb?: string
  theme?: number
  tint?: number
  indexed?: number
}

// Палитра Office 2013+ — если в файле нет своей темы.
const DEFAULT_THEME = [
  'FFFFFF', '000000', 'E7E6E6', '44546A', '4472C4', 'ED7D31',
  'A5A5A5', 'FFC000', '5B9BD5', '70AD47', '0563C1', '954F72'
]

// Стандартная индексированная палитра Excel (0..63).
const INDEXED = [
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '000000', 'FFFFFF', 'FF0000', '00FF00', '0000FF', 'FFFF00', 'FF00FF', '00FFFF',
  '800000', '008000', '000080', '808000', '800080', '008080', 'C0C0C0', '808080',
  '9999FF', '993366', 'FFFFCC', 'CCFFFF', '660066', 'FF8080', '0066CC', 'CCCCFF',
  '000080', 'FF00FF', 'FFFF00', '00FFFF', '800080', '800000', '008080', '0000FF',
  '00CCFF', 'CCFFFF', 'CCFFCC', 'FFFF99', '99CCFF', 'FF99CC', 'CC99FF', 'FFCC99',
  '3366FF', '33CCCC', '99CC00', 'FFCC00', 'FF9900', 'FF6600', '666699', '969696',
  '003366', '339966', '003300', '333300', '993300', '993366', '333399', '333333'
]

/**
 * Палитра темы из theme1.xml. Порядок индексов в стилях: lt1, dk1, lt2, dk2,
 * accent1..6, hlink, folHlink (в XML первые пары записаны как dk1, lt1, dk2, lt2).
 */
export function parseThemeColors(xml: string | undefined): string[] {
  if (!xml) return DEFAULT_THEME
  const scheme = /<a:clrScheme[\s\S]*?<\/a:clrScheme>/.exec(xml)
  if (!scheme) return DEFAULT_THEME
  const pick = (tag: string): string | null => {
    const m = new RegExp(`<a:${tag}>([\\s\\S]*?)</a:${tag}>`).exec(scheme[0])
    if (!m) return null
    const srgb = /srgbClr val="([0-9A-Fa-f]{6})"/.exec(m[1])
    if (srgb) return srgb[1].toUpperCase()
    const sys = /lastClr="([0-9A-Fa-f]{6})"/.exec(m[1])
    return sys ? sys[1].toUpperCase() : null
  }
  const tags = ['lt1', 'dk1', 'lt2', 'dk2', 'accent1', 'accent2', 'accent3',
    'accent4', 'accent5', 'accent6', 'hlink', 'folHlink']
  return tags.map((t, i) => pick(t) ?? DEFAULT_THEME[i])
}

function hexToRgb(hex: string): [number, number, number] {
  return [0, 2, 4].map(i => parseInt(hex.slice(i, i + 2), 16)) as [number, number, number]
}

function rgbToHex(r: number, g: number, b: number): string {
  return [r, g, b].map(v => Math.round(Math.max(0, Math.min(255, v))).toString(16).padStart(2, '0'))
      .join('').toUpperCase()
}

function rgbToHsl(r: number, g: number, b: number): [number, number, number] {
  r /= 255; g /= 255; b /= 255
  const max = Math.max(r, g, b)
  const min = Math.min(r, g, b)
  const l = (max + min) / 2
  if (max === min) return [0, 0, l]
  const d = max - min
  const s = l > 0.5 ? d / (2 - max - min) : d / (max + min)
  let h = 0
  if (max === r) h = (g - b) / d + (g < b ? 6 : 0)
  else if (max === g) h = (b - r) / d + 2
  else h = (r - g) / d + 4
  return [h / 6, s, l]
}

function hslToRgb(h: number, s: number, l: number): [number, number, number] {
  if (s === 0) return [l * 255, l * 255, l * 255]
  const hue = (p: number, q: number, t: number) => {
    if (t < 0) t += 1
    if (t > 1) t -= 1
    if (t < 1 / 6) return p + (q - p) * 6 * t
    if (t < 1 / 2) return q
    if (t < 2 / 3) return p + (q - p) * (2 / 3 - t) * 6
    return p
  }
  const q = l < 0.5 ? l * (1 + s) : l + s - l * s
  const p = 2 * l - q
  return [hue(p, q, h + 1 / 3) * 255, hue(p, q, h) * 255, hue(p, q, h - 1 / 3) * 255]
}

/** Оттенок цвета темы (tint от -1 до 1), как считает Excel — через светлоту HSL. */
export function applyTint(hex: string, tint: number | undefined): string {
  if (!tint) return hex
  const [h, s, l] = rgbToHsl(...hexToRgb(hex))
  const nl = tint < 0 ? l * (1 + tint) : l * (1 - tint) + tint
  return rgbToHex(...hslToRgb(h, s, nl))
}

/** Цвет xlsx -> "#RRGGBB" или null (авто/нет цвета). */
export function resolveColor(c: XlsxColor | undefined, theme: string[]): string | null {
  if (!c) return null
  let hex: string | null = null
  if (c.argb && /^[0-9A-Fa-f]{6,8}$/.test(c.argb)) {
    // полностью прозрачный argb (00xxxxxx) встречается у «авто» цветов
    hex = c.argb.slice(-6).toUpperCase()
  } else if (typeof c.theme === 'number') {
    hex = theme[c.theme] ?? null
  } else if (typeof c.indexed === 'number') {
    if (c.indexed === 64 || c.indexed === 65) return null // системные «авто»
    hex = INDEXED[c.indexed] ?? null
  }
  if (!hex) return null
  return '#' + applyTint(hex, c.tint)
}

/** CSS-цвет (#rgb, #rrggbb, rgb(), имя) -> "RRGGBB" или null. */
export function cssToRgb(color: string | undefined): string | null {
  if (!color) return null
  const c = color.trim().toLowerCase()
  const hex = /^#([0-9a-f]{3}|[0-9a-f]{6})$/.exec(c)
  if (hex) {
    const h = hex[1].length === 3 ? hex[1].split('').map(x => x + x).join('') : hex[1]
    return h.toUpperCase()
  }
  const rgb = /^rgba?\(\s*(\d+)\s*,\s*(\d+)\s*,\s*(\d+)/.exec(c)
  if (rgb) return rgbToHex(+rgb[1], +rgb[2], +rgb[3])
  const NAMED: Record<string, string> = {
    black: '000000', white: 'FFFFFF', red: 'FF0000', green: '008000', blue: '0000FF',
    yellow: 'FFFF00', orange: 'FFA500', gray: '808080', grey: '808080', purple: '800080'
  }
  return NAMED[c] ?? null
}
