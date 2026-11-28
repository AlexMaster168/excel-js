// Перевод стилей ячейки между нашей моделью (CellStyles) и стилями ExcelJS.

import type {BorderSide, BorderStyle, CellBorder, CellStyles} from '@/redux/types'
import {cssToRgb, resolveColor} from '@core/xlsx/theme'
import type {XlsxColor} from '@core/xlsx/theme'

export {cssToRgb}

/** Подмножество стиля ExcelJS, с которым мы работаем. */
export interface XStyle {
  numFmt?: string
  font?: {
    name?: string
    size?: number
    bold?: boolean
    italic?: boolean
    underline?: boolean | string
    strike?: boolean
    color?: XlsxColor
  }
  fill?: {type?: string; pattern?: string; fgColor?: XlsxColor; bgColor?: XlsxColor}
  alignment?: {horizontal?: string; vertical?: string; wrapText?: boolean}
  border?: Partial<Record<'top' | 'right' | 'bottom' | 'left', {style?: string; color?: XlsxColor}>>
}

/** Шрифт по умолчанию книги — его не пишем в стили каждой ячейки. */
export interface DefaultFont {
  name: string
  size: number
}

const BORDER_IN: Record<string, BorderStyle> = {
  hair: 'thin', thin: 'thin', medium: 'medium', thick: 'thick', double: 'double',
  dotted: 'dotted', dashed: 'dashed', mediumDashed: 'dashed', dashDot: 'dashed',
  mediumDashDot: 'dashed', dashDotDot: 'dotted', mediumDashDotDot: 'dashed', slantDashDot: 'dashed'
}

/** Стиль ExcelJS -> наш стиль (только отличия от умолчаний). */
export function fromExcelStyle(
    s: XStyle | undefined,
    theme: string[],
    def: DefaultFont
): CellStyles | undefined {
  if (!s) return undefined
  const out: CellStyles = {}
  const f = s.font
  if (f) {
    if (f.bold) out.fontWeight = 'bold'
    if (f.italic) out.fontStyle = 'italic'
    const deco = [f.underline && f.underline !== 'none' ? 'underline' : '', f.strike ? 'line-through' : '']
        .filter(Boolean).join(' ')
    if (deco) out.textDecoration = deco
    if (f.size && Math.abs(f.size - def.size) > 0.01) out.fontSize = `${f.size}pt`
    if (f.name && f.name !== def.name) out.fontFamily = f.name
    const color = resolveColor(f.color, theme)
    if (color && color !== '#000000') out.color = color
  }
  const fill = s.fill
  if (fill && fill.type === 'pattern' && fill.pattern && fill.pattern !== 'none') {
    // у solid цвет в fgColor; у штриховок берём основной цвет как приближение
    const bg = resolveColor(fill.fgColor, theme) ?? resolveColor(fill.bgColor, theme)
    if (bg && bg !== '#FFFFFF') out.backgroundColor = bg
  }
  const al = s.alignment
  if (al) {
    const h = al.horizontal
    if (h === 'center' || h === 'centerContinuous' || h === 'distributed') out.textAlign = 'center'
    else if (h === 'right') out.textAlign = 'right'
    else if (h === 'left' || h === 'fill') out.textAlign = 'left'
    else if (h === 'justify') out.textAlign = 'justify'
    if (al.vertical === 'top') out.verticalAlign = 'top'
    else if (al.vertical === 'middle' || al.vertical === 'center' || al.vertical === 'distributed') {
      out.verticalAlign = 'middle'
    }
    if (al.wrapText) out.wrap = true
  }
  if (s.border) {
    const border: CellBorder = {}
    for (const side of ['top', 'right', 'bottom', 'left'] as const) {
      const b = s.border[side]
      if (b && b.style && BORDER_IN[b.style]) {
        border[side] = {style: BORDER_IN[b.style], color: resolveColor(b.color, theme) ?? '#000000'}
      }
    }
    if (Object.keys(border).length) out.border = border
  }
  if (s.numFmt && !/^general$/i.test(s.numFmt)) out.numFmt = s.numFmt
  return Object.keys(out).length ? out : undefined
}

const argb = (css: string | undefined): {argb: string} | undefined => {
  const rgb = cssToRgb(css)
  return rgb ? {argb: 'FF' + rgb} : undefined
}

/** Размер шрифта в пунктах из "11pt" / "14px" / "14". */
export function fontSizePt(size: string | undefined): number | null {
  if (!size) return null
  const n = parseFloat(size)
  if (!(n > 0)) return null
  return /pt$/i.test(size.trim()) ? n : Math.round(n * 0.75 * 2) / 2
}

function borderOut(b: BorderSide | undefined) {
  if (!b) return undefined
  return {style: b.style, color: argb(b.color) ?? {argb: 'FF000000'}}
}

/** Наш стиль -> стиль ExcelJS (undefined, если всё по умолчанию). */
export function toExcelStyle(st: CellStyles | undefined, def: DefaultFont): XStyle | undefined {
  if (!st) return undefined
  const out: XStyle = {}
  const font: NonNullable<XStyle['font']> = {}
  if (st.fontWeight === 'bold') font.bold = true
  if (st.fontStyle === 'italic') font.italic = true
  if (st.textDecoration?.includes('underline')) font.underline = true
  if (st.textDecoration?.includes('line-through')) font.strike = true
  const color = argb(st.color)
  if (color) font.color = color
  const size = fontSizePt(st.fontSize)
  if (size) font.size = size
  if (st.fontFamily) font.name = st.fontFamily
  if (Object.keys(font).length) {
    out.font = {name: def.name, size: def.size, ...font}
  }
  const bg = argb(st.backgroundColor)
  if (bg) out.fill = {type: 'pattern', pattern: 'solid', fgColor: bg, bgColor: bg}
  const al: NonNullable<XStyle['alignment']> = {}
  if (st.textAlign && ['left', 'center', 'right', 'justify'].includes(st.textAlign)) {
    al.horizontal = st.textAlign
  }
  if (st.verticalAlign === 'top' || st.verticalAlign === 'middle') al.vertical = st.verticalAlign
  if (st.wrap) al.wrapText = true
  if (Object.keys(al).length) out.alignment = al
  if (st.border) {
    const b: NonNullable<XStyle['border']> = {}
    for (const side of ['top', 'right', 'bottom', 'left'] as const) {
      const v = borderOut(st.border[side])
      if (v) b[side] = v
    }
    if (Object.keys(b).length) out.border = b
  }
  if (st.numFmt && !/^general$/i.test(st.numFmt)) out.numFmt = st.numFmt
  return Object.keys(out).length ? out : undefined
}
