// Графики в .xlsx (DrawingML): генерация chart/drawing XML при экспорте и разбор
// при импорте. График — подписи + одна или несколько серий типа bar/line/pie.

import {colToLetters, lettersToCol} from '@core/formula/cellRef'
import {quoteSheetName} from '@core/formula/refShift'
import type {CellRange, ChartStack, ChartType} from '@/redux/types'

const EMU = 9525 // EMU в одном пикселе
export const CHART_W = 340
export const CHART_H = 230

const xml = (s: string) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;')

function absRange(sheet: string, g: CellRange): string {
  const a = `$${colToLetters(g.c1)}$${g.r1 + 1}`
  const b = `$${colToLetters(g.c2)}$${g.r2 + 1}`
  return `${quoteSheetName(sheet)}!${a === b ? a : `${a}:${b}`}`
}

export interface ChartSeriesExport {
  val: CellRange
  name: {r: number; c: number} | null
  values: number[]
  seriesName: string
}

export interface ChartExport {
  type: ChartType
  title: string
  sheetName: string
  cat: CellRange | null
  labels: string[]
  series: ChartSeriesExport[]
  /** Числовые X (точечная). */
  xs?: number[]
  /** Индексы серий на вспомогательной оси. */
  secondary?: number[]
  /** Накопление (гистограмма, линейчатая, с областями). */
  stack?: ChartStack
}

function strCache(items: string[]): string {
  return `<c:strCache><c:ptCount val="${items.length}"/>` +
    items.map((v, i) => `<c:pt idx="${i}"><c:v>${xml(v)}</c:v></c:pt>`).join('') + '</c:strCache>'
}

function numCache(items: number[]): string {
  return '<c:numCache><c:formatCode>General</c:formatCode>' +
    `<c:ptCount val="${items.length}"/>` +
    items.map((v, i) => `<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`).join('') + '</c:numCache>'
}

const CAT_AX = (id: number, cross: number, del: boolean, pos: 'b' | 'l' = 'b') =>
  `<c:catAx><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="${del ? 1 : 0}"/>` +
  `<c:axPos val="${pos}"/><c:numFmt formatCode="General" sourceLinked="1"/><c:tickLblPos val="low"/>` +
  `<c:crossAx val="${cross}"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>`

const VAL_AX = (id: number, cross: number, pos: 'l' | 'r' | 'b', opts: {grid?: boolean; crosses?: string; between?: boolean} = {}) =>
  `<c:valAx><c:axId val="${id}"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/>` +
  `<c:axPos val="${pos}"/>${opts.grid ? '<c:majorGridlines/>' : ''}<c:numFmt formatCode="General" sourceLinked="1"/>` +
  `<c:tickLblPos val="nextTo"/><c:crossAx val="${cross}"/><c:crosses val="${opts.crosses || 'autoZero'}"/>` +
  (opts.between === false ? '' : '<c:crossBetween val="between"/>') + '</c:valAx>'

/** xl/charts/chartN.xml */
export function chartXml(ch: ChartExport): string {
  const ref = (g: CellRange) => xml(absRange(ch.sheetName, g))
  const cat = (tag: 'cat' | 'xVal') => (ch.cat
    ? tag === 'xVal' && ch.xs
      ? `<c:xVal><c:numRef><c:f>${ref(ch.cat)}</c:f>${numCache(ch.xs)}</c:numRef></c:xVal>`
      : `<c:${tag}><c:strRef><c:f>${ref(ch.cat)}</c:f>${strCache(ch.labels)}</c:strRef></c:${tag}>`
    : '')
  const isPie = ch.type === 'pie' || ch.type === 'doughnut'
  // у круговой диаграммы — только первая серия, как и у нас на листе
  const list = isPie ? ch.series.slice(0, 1) : ch.series
  const sec = new Set(isPie || ch.type === 'scatter' || ch.type === 'hbar' || list.length < 2 ? [] : (ch.secondary || []).filter(i => i < list.length))
  // накопление — у гистограммы, линейчатой и областей с несколькими сериями
  const stack = ['bar', 'hbar', 'area'].includes(ch.type) && list.length > 1 ? ch.stack : undefined
  const grouping = (dflt: string) => (stack === 'percent' ? 'percentStacked' : stack === 'stacked' ? 'stacked' : dflt)
  if (sec.size === list.length) sec.delete(0)
  const serXml = (s: ChartSeriesExport, i: number, kind: ChartType) => {
    const tx = s.name
      ? `<c:tx><c:strRef><c:f>${ref({r1: s.name.r, c1: s.name.c, r2: s.name.r, c2: s.name.c})}</c:f>${strCache([s.seriesName])}</c:strRef></c:tx>`
      : ''
    const nums = `<c:numRef><c:f>${ref(s.val)}</c:f>${numCache(s.values)}</c:numRef>`
    if (kind === 'scatter') {
      return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${tx}<c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr>` +
        `<c:marker><c:symbol val="circle"/><c:size val="5"/></c:marker>${cat('xVal')}<c:yVal>${nums}</c:yVal><c:smooth val="0"/></c:ser>`
    }
    const marker = kind === 'line' ? '<c:marker><c:symbol val="circle"/><c:size val="5"/></c:marker>' : ''
    // столбцы ниже нуля — без инверсии цвета (иначе Excel красит их белым)
    const invert = kind === 'bar' || kind === 'hbar' ? '<c:invertIfNegative val="0"/>' : ''
    return `<c:ser><c:idx val="${i}"/><c:order val="${i}"/>${tx}${invert}${marker}${cat('cat')}<c:val>${nums}</c:val>${kind === 'line' ? '<c:smooth val="0"/>' : ''}</c:ser>`
  }
  /** Группа диаграммы одного типа с осями ax1/ax2. */
  const group = (kind: ChartType, items: Array<[ChartSeriesExport, number]>, ax1: number, ax2: number) => {
    const ser = items.map(([x, i]) => serXml(x, i, kind)).join('')
    const axes = `<c:axId val="${ax1}"/><c:axId val="${ax2}"/>`
    switch (kind) {
      case 'pie': return `<c:pieChart><c:varyColors val="1"/>${ser}<c:firstSliceAng val="0"/></c:pieChart>`
      case 'doughnut': return `<c:doughnutChart><c:varyColors val="1"/>${ser}<c:firstSliceAng val="0"/><c:holeSize val="55"/></c:doughnutChart>`
      case 'line': return `<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${ser}<c:marker val="1"/>${axes}</c:lineChart>`
      case 'area': return `<c:areaChart><c:grouping val="${grouping('standard')}"/><c:varyColors val="0"/>${ser}${axes}</c:areaChart>`
      case 'scatter': return `<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${ser}${axes}</c:scatterChart>`
      default: return `<c:barChart><c:barDir val="${kind === 'hbar' ? 'bar' : 'col'}"/><c:grouping val="${grouping('clustered')}"/>` +
        `<c:varyColors val="0"/>${ser}<c:gapWidth val="150"/>${stack ? '<c:overlap val="100"/>' : ''}${axes}</c:barChart>`
    }
  }
  const items = list.map((x, i) => [x, i] as [ChartSeriesExport, number])
  let plot = group(ch.type, items.filter(([, i]) => !sec.has(i)), 50010, 50020)
  if (ch.type === 'scatter') {
    plot += VAL_AX(50010, 50020, 'b', {between: false}) + VAL_AX(50020, 50010, 'l', {grid: true, between: false})
  } else if (ch.type === 'hbar') {
    // линейчатая: категории слева, значения снизу
    plot += CAT_AX(50010, 50020, false, 'l') + VAL_AX(50020, 50010, 'b', {grid: true})
  } else if (!isPie) {
    plot += CAT_AX(50010, 50020, false) + VAL_AX(50020, 50010, 'l', {grid: true})
  }
  if (sec.size) {
    // вспомогательная ось: у гистограммы серии справа — линией (комбинированная диаграмма)
    const kind: ChartType = ch.type === 'bar' ? 'line' : ch.type
    // вспомогательная группа областей — без накопления
    const saved = stack
    plot += (kind === 'area' && saved ? group(kind, items.filter(([, i]) => sec.has(i)), 50030, 50040).replace(/<c:grouping val="\w+"\/>/, '<c:grouping val="standard"/>')
      : group(kind, items.filter(([, i]) => sec.has(i)), 50030, 50040)) +
      CAT_AX(50030, 50040, true) + VAL_AX(50040, 50030, 'r', {crosses: 'max'})
  }
  const title = ch.title
    ? `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:t>${xml(ch.title)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>`
    : '<c:autoTitleDeleted val="0"/>'
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" ' +
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<c:roundedCorners val="0"/>' +
    `<c:chart>${title}<c:plotArea><c:layout/>${plot}</c:plotArea>` +
    `<c:legend><c:legendPos val="${isPie ? 'r' : 'b'}"/><c:overlay val="0"/></c:legend>` +
    '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart></c:chartSpace>'
}

/** Позиция в пикселях -> якорь (столбец/строка + смещение) по размерам линий. */
function anchorOf(px: number, size: (i: number) => number): {i: number; off: number} {
  let i = 0
  let left = Math.max(0, px)
  for (; i < 16000; i++) {
    const s = size(i)
    if (left < s) break
    left -= s
  }
  return {i, off: Math.round(left * EMU)}
}

export interface ChartPlacement {
  x: number
  y: number
  w?: number
  h?: number
}

/** xl/drawings/drawingN.xml: по якорю на график, rId1..rIdN. */
export function drawingXml(
    items: ChartPlacement[],
    colSize: (i: number) => number,
    rowSize: (i: number) => number
): string {
  const anchors = items.map((p, k) => {
    const from = {c: anchorOf(p.x, colSize), r: anchorOf(p.y, rowSize)}
    const to = {c: anchorOf(p.x + (p.w || CHART_W), colSize), r: anchorOf(p.y + (p.h || CHART_H), rowSize)}
    return '<xdr:twoCellAnchor editAs="oneCell">' +
      `<xdr:from><xdr:col>${from.c.i}</xdr:col><xdr:colOff>${from.c.off}</xdr:colOff><xdr:row>${from.r.i}</xdr:row><xdr:rowOff>${from.r.off}</xdr:rowOff></xdr:from>` +
      `<xdr:to><xdr:col>${to.c.i}</xdr:col><xdr:colOff>${to.c.off}</xdr:colOff><xdr:row>${to.r.i}</xdr:row><xdr:rowOff>${to.r.off}</xdr:rowOff></xdr:to>` +
      `<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${k + 2}" name="Chart ${k + 1}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>` +
      '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic>' +
      '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
      `<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId${k + 1}"/>` +
      '</a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>'
  }).join('')
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" ' +
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
    `xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${anchors}</xdr:wsDr>`
}

// ---------------- импорт ----------------

export interface ParsedChart {
  type: ChartType
  title: string
  /** Ссылки серии как в файле: Лист!$A$2:$A$5. */
  refs: string[]
  /** Порядковые номера серий на вспомогательной оси. */
  secondary?: number[]
  stack?: ChartStack
}

const decode = (s: string) => s.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'").replace(/&amp;/g, '&')

/** Тип, заголовок и ссылки первой серии из chartN.xml. */
export function parseChartXml(text: string): ParsedChart | null {
  const kind = /<c:(barChart|bar3DChart|lineChart|line3DChart|areaChart|area3DChart|pieChart|pie3DChart|doughnutChart|scatterChart|radarChart)\b/.exec(text)
  if (!kind) return null
  const k = kind[1]
  const first = new RegExp(`<c:${k}>([\\s\\S]*?)</c:${k}>`).exec(text)?.[1] || ''
  const horizontal = /^bar/.test(k) && /<c:barDir val="bar"\/>/.test(first)
  const type: ChartType = /^pie/.test(k) ? 'pie' : /^doughnut/.test(k) ? 'doughnut' : /^area/.test(k) ? 'area'
    : /^scatter/.test(k) ? 'scatter' : /^(line|radar)/.test(k) ? 'line' : horizontal ? 'hbar' : 'bar'
  const grp = /^(bar|area)/.test(k) ? /<c:grouping val="(\w+)"\/>/.exec(first)?.[1] : undefined
  const stack: ChartStack | undefined = grp === 'stacked' ? 'stacked' : grp === 'percentStacked' ? 'percent' : undefined
  let title = ''
  const t = /<c:title>([\s\S]*?)<\/c:title>/.exec(text)
  if (t) {
    title = [...t[1].matchAll(/<a:t>([\s\S]*?)<\/a:t>/g)].map(m => decode(m[1])).join('')
    if (!title) {
      const v = /<c:v>([\s\S]*?)<\/c:v>/.exec(t[1])
      if (v) title = decode(v[1])
    }
  }
  // ссылки всех серий: из них собирается общий диапазон графика
  const refs = [...text.matchAll(/<c:ser>([\s\S]*?)<\/c:ser>/g)]
      .flatMap(s => [...s[1].matchAll(/<c:f>([\s\S]*?)<\/c:f>/g)].map(m => decode(m[1])))
  // серии групп, чья ось значений справа, — на вспомогательной оси
  const rightAxes = new Set([...text.matchAll(/<c:valAx>([\s\S]*?)<\/c:valAx>/g)]
      .filter(m => /<c:axPos val="r"\/>/.test(m[1]))
      .map(m => /<c:axId val="(\d+)"\/>/.exec(m[1])?.[1]))
  const secondary: number[] = []
  for (const g of text.matchAll(/<c:(?:bar|line|area|scatter|radar)(?:3D)?Chart>([\s\S]*?)<\/c:(?:bar|line|area|scatter|radar)(?:3D)?Chart>/g)) {
    const ids = [...g[1].matchAll(/<c:axId val="(\d+)"\/>/g)].map(m => m[1])
    if (!ids.some(id => rightAxes.has(id))) continue
    for (const ser of g[1].matchAll(/<c:ser>([\s\S]*?)<\/c:ser>/g)) {
      const order = /<c:order val="(\d+)"\/>/.exec(ser[1])
      if (order) secondary.push(+order[1])
    }
  }
  return {type, title, refs, ...(secondary.length ? {secondary} : {}), ...(stack ? {stack} : {})}
}

/** Разбор "Лист!$A$1:$B$5" -> имя листа и диапазон. */
export function parseSheetRange(ref: string): {sheet: string; range: CellRange} | null {
  const m = /^(?:'((?:[^']|'')+)'|([^!]+))!\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?$/i.exec(ref.trim())
  if (!m) return null
  const r1 = +m[4] - 1
  const c1 = lettersToCol(m[3])
  const r2 = m[6] ? +m[6] - 1 : r1
  const c2 = m[5] ? lettersToCol(m[5]) : c1
  return {
    sheet: m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2],
    range: {r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2)}
  }
}

export interface ParsedAnchor {
  col: number
  colOff: number
  row: number
  rowOff: number
  /** r:id графика в связях рисунка. */
  rid: string
}

/** Якоря графиков из drawingN.xml (картинки и фигуры пропускаются). */
export function parseDrawingXml(text: string): ParsedAnchor[] {
  const out: ParsedAnchor[] = []
  for (const m of text.matchAll(/<xdr:(twoCellAnchor|oneCellAnchor|absoluteAnchor)\b[\s\S]*?<\/xdr:\1>/g)) {
    const block = m[0]
    const rid = /<c:chart\b[^>]*r:id="([^"]+)"/.exec(block)
    if (!rid) continue
    const from = /<xdr:from>([\s\S]*?)<\/xdr:from>/.exec(block)
    const num = (tag: string) => {
      const x = from && new RegExp(`<xdr:${tag}>(-?\\d+)</xdr:${tag}>`).exec(from[1])
      return x ? +x[1] : 0
    }
    out.push({col: num('col'), colOff: num('colOff') / EMU, row: num('row'), rowOff: num('rowOff') / EMU, rid: rid[1]})
  }
  return out
}

/** Связи из *.rels: Id -> Target. */
export function parseRels(text: string): Map<string, {target: string; type: string}> {
  const map = new Map<string, {target: string; type: string}>()
  for (const m of text.matchAll(/<Relationship\b([^>]*)\/?>/g)) {
    const attr = (n: string) => new RegExp(`${n}="([^"]*)"`).exec(m[1])?.[1] || ''
    map.set(attr('Id'), {target: attr('Target'), type: attr('Type')})
  }
  return map
}

/** Путь цели связи относительно папки файла-источника. */
export function resolvePath(baseFile: string, target: string): string {
  if (target.startsWith('/')) return target.slice(1)
  const parts = baseFile.split('/').slice(0, -1)
  for (const seg of target.split('/')) {
    if (seg === '..') parts.pop()
    else if (seg !== '.') parts.push(seg)
  }
  return parts.join('/')
}
