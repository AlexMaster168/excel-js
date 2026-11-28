// Рендер видимого окна листа (виртуализация строк и столбцов).
// Шапка, номера строк и закреплённые области — position: sticky, поэтому
// прокрутка плавная и без JS-синхронизации.

import {escapeHtml} from '@core/utils'
import {colToLetters} from '@core/formula'
import {renderChartSvg} from '@core/chart/render'
import {chartDataFromRange} from '@core/chart/data'
import {ADD_SIZE, HEADER_HEIGHT, ROW_HEAD_WIDTH} from './geometry'
import {t} from '@/i18n'
import {iconSvg} from '@core/format/icons'

const BORDER_WIDTH = {thin: 1, medium: 2, thick: 3, double: 3, dashed: 1, dotted: 1}
const BORDER_CSS = {thin: 'solid', medium: 'solid', thick: 'solid', double: 'double', dashed: 'dashed', dotted: 'dotted'}

/** Карта объединений: id -> {master, range} для быстрого доступа при рендере. */
export function mergeIndex(sheet) {
  const map = new Map()
  for (const m of sheet.merges || []) {
    for (let r = m.r1; r <= m.r2; r++) {
      for (let c = m.c1; c <= m.c2; c++) {
        map.set(`${r}:${c}`, m)
      }
    }
  }
  return map
}

/** Классы оформления таблицы-объекта (шапка / зебра / рамка). */
function tableClasses(tables, r, c) {
  for (const t of tables) {
    const g = t.range
    if (r < g.r1 || r > g.r2 || c < g.c1 || c > g.c2) continue
    let cls = ' in-table'
    if (r === g.r1) cls += ' table-head tb-top'
    else if ((r - g.r1) % 2 === 0) cls += ' table-alt'
    if (r === g.r2) cls += ' tb-bottom'
    if (c === g.c1) cls += ' tb-left'
    if (c === g.c2) cls += ' tb-right'
    return cls
  }
  return ''
}

function fontSizeCss(size) {
  if (!size) return ''
  return /pt$|px$/.test(size) ? size : size + 'px'
}

/** Инлайновый CSS ячейки из её стиля + выравнивание по типу значения. */
export function cellCss(st, disp) {
  let css = ''
  const align = st.textAlign || disp.align
  if (align === 'center') css += 'justify-content:center;text-align:center;'
  else if (align === 'right') css += 'justify-content:flex-end;text-align:right;'
  else if (align === 'justify') css += 'text-align:justify;'
  if (st.verticalAlign === 'top') css += 'align-items:flex-start;'
  else if (st.verticalAlign === 'middle') css += 'align-items:center;'
  if (st.fontWeight === 'bold') css += 'font-weight:bold;'
  if (st.fontStyle === 'italic') css += 'font-style:italic;'
  if (st.textDecoration && st.textDecoration !== 'none') css += `text-decoration:${st.textDecoration};`
  const color = disp.color || st.color
  if (color) css += `color:${color};`
  if (st.backgroundColor) css += `background:${st.backgroundColor};`
  if (st.fontSize) css += `font-size:${fontSizeCss(st.fontSize)};`
  if (st.fontFamily) css += `font-family:"${st.fontFamily.replace(/"/g, '')}",sans-serif;`
  const b = st.border
  if (b) {
    if (b.right) css += `border-right:${BORDER_WIDTH[b.right.style] || 1}px ${BORDER_CSS[b.right.style] || 'solid'} ${b.right.color};`
    if (b.bottom) css += `border-bottom:${BORDER_WIDTH[b.bottom.style] || 1}px ${BORDER_CSS[b.bottom.style] || 'solid'} ${b.bottom.color};`
    const shadows = []
    if (b.top) shadows.push(`inset 0 ${BORDER_WIDTH[b.top.style] || 1}px 0 ${b.top.color}`)
    if (b.left) shadows.push(`inset ${BORDER_WIDTH[b.left.style] || 1}px 0 0 ${b.left.color}`)
    if (shadows.length) css += `box-shadow:${shadows.join(',')};`
  }
  return css
}

/**
 * HTML ячейки.
 * @param ctx контекст рендера (см. renderGrid)
 */
function cellHtml(ctx, r, c, stickyLeft) {
  const {sheet, display, sheetIndex, geo, merges, tables} = ctx
  const id = `${r}:${c}`
  const m = merges.get(id)
  const w = geo.cols.size(c)
  if (w === 0 && !(m && m.r1 === r && m.c1 === c)) return ''
  let cls = 'cell' + tableClasses(tables, r, c)
  let style = `width:${w}px;`
  if (stickyLeft !== null) {
    cls += ' frozen-col'
    style += `left:${stickyLeft}px;`
  }
  if (m) {
    if (r !== m.r1 || c !== m.c1) {
      return `<div class="${cls} merged-hidden" data-id="${id}" style="${style}"></div>`
    }
    const mw = geo.cols.span(m.c1, m.c2)
    const mh = geo.rows.span(m.r1, m.r2)
    cls += ' merged-master'
    style = `width:${mw}px;height:${mh}px;margin-right:${w - mw}px;` + (stickyLeft !== null ? `left:${stickyLeft}px;` : '')
  }
  let st = sheet.stylesState[id] || {}
  let disp = display.cell(sheetIndex, r, c)
  const cf = ctx.cf && ctx.cf.active ? ctx.cf.cell(r, c) : null
  if (cf && cf.style) {
    st = {...st, ...cf.style}
    if (cf.style.color) disp = {...disp, color: undefined}
  }
  style += cellCss(st, disp)
  if (st.wrap) cls += ' wrap'
  else if (disp.text && !m && (st.textAlign || disp.align) === 'left') {
    // текст «переливается» в пустые ячейки справа, как в Excel
    const next = sheet.dataState[`${r}:${c + 1}`]
    // соседняя ячейка может быть пустой, но занятой разлитым массивом
    if ((next === undefined || next === '') && !merges.get(`${r}:${c + 1}`) &&
      display.cell(sheetIndex, r, c + 1).text === '') cls += ' spill'
  }
  if (sheet.comments && sheet.comments[id]) cls += ' has-note'
  const af = ctx.filter
  let fbtn = ''
  if (af && r === af.range.r1 && c >= af.range.c1 && c <= af.range.c2) {
    const on = !!af.columns[c]
    cls += ' flt-head'
    fbtn = `<span class="flt-btn${on ? ' on' : ''}" data-filter-col="${c}" title="${escapeHtml(t(on ? 'filter.active' : 'filter.button'))}">` +
      `<i class="material-icons">${on ? 'filter_alt' : 'arrow_drop_down'}</i></span>`
  }
  let deco = ''
  if (cf && cf.bar) {
    const b = cf.bar
    // полоса от оси: положительная — градиент вправо, отрицательная — влево
    const grad = b.negative ? `linear-gradient(270deg,${b.color},${b.color}33)` : `linear-gradient(90deg,${b.color},${b.color}33)`
    deco += `<div class="cf-bar${b.negative ? ' neg' : ''}" style="left:calc(2px + (100% - 4px) * ${b.from.toFixed(4)});width:calc((100% - 4px) * ${(b.to - b.from).toFixed(4)});background:${grad}"></div>`
    if (b.axis !== undefined) deco += `<div class="cf-axis" style="left:calc(2px + (100% - 4px) * ${b.axis.toFixed(4)})"></div>`
  }
  const spark = ctx.sparks && ctx.sparks.get(id)
  if (spark) deco += `<div class="spark">${spark}</div>`
  let text = escapeHtml(disp.text)
  if (cf && cf.icon) {
    cls += ' has-icon'
    deco += `<span class="cf-icon">${iconSvg(cf.icon.set, cf.icon.index)}</span>`
    if (cf.icon.hideValue) text = ''
  }
  return `<div class="${cls}" data-id="${id}" style="${style}">${deco}<div class="cv">${text}</div>${fbtn}</div>`
}

function colHeaderHtml(ctx, c, stickyLeft) {
  const {sheet, geo} = ctx
  if (geo.cols.size(c) === 0) return ''
  const title = sheet.colTitles[c] || colToLetters(c)
  const sticky = stickyLeft !== null ? ` frozen-col" style="width:${geo.cols.size(c)}px;left:${stickyLeft}px` : `" style="width:${geo.cols.size(c)}px`
  const gap = c > 0 && sheet.hiddenCols && sheet.hiddenCols[c - 1] ? ' after-hidden' : ''
  return `<div class="col-head${gap}${sticky}" data-col="${c}" data-col-header>` +
    `<span class="col-title" data-col="${c}">${escapeHtml(title)}</span>` +
    `<div class="col-resize" data-resize="col" data-col="${c}"></div></div>`
}

function rowHtml(ctx, r, top) {
  const {sheet, geo, win, freeze} = ctx
  const h = geo.rows.size(r)
  if (h === 0) return ''
  const title = escapeHtml(sheet.rowTitles[r] || String(r + 1))
  let headCls = 'row-head'
  if (r > 0 && sheet.hiddenRows && sheet.hiddenRows[r - 1]) headCls += ' after-hidden'
  const af = ctx.filter
  if (af && af.active && r > af.range.r1 && r <= af.range.r2) headCls += ' filtered'
  let out = `<div class="grid-row${top !== null ? ' frozen-row' : ''}" data-row="${r}" style="height:${h}px;width:${ctx.width}px;${top !== null ? `top:${top}px;` : ''}">`
  out += `<div class="${headCls}" data-row="${r}" data-row-header><span class="row-title" data-row="${r}">${title}</span>` +
    `<div class="row-resize" data-resize="row" data-row="${r}"></div></div>`
  for (let c = 0; c < freeze.cols; c++) {
    out += cellHtml(ctx, r, c, ROW_HEAD_WIDTH + geo.cols.offset(c))
  }
  const lead = geo.cols.offset(win.c0) - geo.cols.offset(freeze.cols)
  if (lead > 0) out += `<div class="spacer" style="width:${lead}px"></div>`
  for (let c = Math.max(win.c0, freeze.cols); c <= win.c1; c++) {
    out += cellHtml(ctx, r, c, null)
  }
  return out + '</div>'
}

function headerRowHtml(ctx) {
  const {geo, win, freeze, sheet} = ctx
  let out = `<div class="grid-row grid-head" style="height:${HEADER_HEIGHT}px;width:${ctx.width}px">`
  out += `<div class="corner" data-action="select-all" title="${escapeHtml(t('table.selectAll'))}"></div>`
  for (let c = 0; c < freeze.cols; c++) {
    out += colHeaderHtml(ctx, c, ROW_HEAD_WIDTH + geo.cols.offset(c))
  }
  const lead = geo.cols.offset(win.c0) - geo.cols.offset(freeze.cols)
  if (lead > 0) out += `<div class="spacer" style="width:${lead}px"></div>`
  for (let c = Math.max(win.c0, freeze.cols); c <= win.c1; c++) {
    out += colHeaderHtml(ctx, c, null)
  }
  if (win.c1 >= sheet.colsCount - 1) {
    out += `<div class="col-add" data-action="add-col" title="${escapeHtml(t('table.addCol'))}">+</div>`
  }
  return out + '</div>'
}

export const CHART_KEYS = {bar: 'chart.bar', hbar: 'chart.hbar', line: 'chart.line', area: 'chart.area', scatter: 'chart.scatter', pie: 'chart.pie', doughnut: 'chart.doughnut'}

function overlayHtml(ctx) {
  const {sheet, geo, display, sheetIndex} = ctx
  const read = (r, c) => display.cell(sheetIndex, r, c)
  const charts = (sheet.charts || []).map((chart, i) => {
    const data = chartDataFromRange(sheet, chart.range, read)
    const svg = renderChartSvg(chart.type, data, {secondary: chart.secondary, stack: chart.stack, empty: t('chart.empty')})
    const left = typeof chart.x === 'number' ? chart.x : 60 + (i % 2) * 350
    const top = typeof chart.y === 'number' ? chart.y : 60 + Math.floor(i / 2) * 250
    const label = chart.title || t(CHART_KEYS[chart.type] || 'chart.bar')
    return `<div class="chart-card" data-chart="${chart.id}" style="left:${left}px;top:${top}px">` +
      `<div class="chart-card__head" data-chart-head="${chart.id}">` +
      `<span class="chart-card__title" title="${escapeHtml(label)}">${escapeHtml(label)}</span>` +
      `<span class="chart-card__menu" data-action="chart-menu" data-chart="${chart.id}" title="${escapeHtml(t('chart.menu'))}"><i class="material-icons">more_vert</i></span>` +
      `<span class="chart-card__close" data-action="remove-chart" data-chart="${chart.id}" title="${escapeHtml(t('chart.remove'))}">&times;</span>` +
      `</div><div class="chart-card__body">${svg}</div></div>`
  }).join('')
  const badges = (sheet.tables || []).map(tb => {
    const x = ROW_HEAD_WIDTH + geo.cols.offset(tb.range.c1)
    const y = HEADER_HEIGHT + geo.rows.offset(tb.range.r1)
    return `<span class="table-badge" data-table-move="${tb.id}" style="left:${x}px;top:${y}px" ` +
      `title="${escapeHtml(t('table.dragTable', {name: tb.name}))}">${escapeHtml(tb.name)}</span>`
  }).join('')
  if (!charts && !badges) return ''
  return `<div class="table-overlay">${charts}${badges}</div>`
}

/**
 * Полный HTML сетки для окна win = {r0, r1, c0, c1}.
 * ctx: {sheet, sheetIndex, display, geo, win, freeze, merges, tables, width, height}
 */
export function renderGrid(ctx) {
  const {geo, win, freeze, sheet} = ctx
  let out = `<div class="grid${sheet.hideGrid ? ' no-grid' : ''}" style="width:${ctx.width}px;height:${ctx.height}px">`
  out += headerRowHtml(ctx)
  for (let r = 0; r < freeze.rows; r++) {
    out += rowHtml(ctx, r, HEADER_HEIGHT + geo.rows.offset(r))
  }
  const lead = geo.rows.offset(win.r0) - geo.rows.offset(freeze.rows)
  if (lead > 0) out += `<div class="spacer-row" style="height:${lead}px"></div>`
  for (let r = Math.max(win.r0, freeze.rows); r <= win.r1; r++) {
    out += rowHtml(ctx, r, null)
  }
  const tail = geo.rows.total - geo.rows.offset(win.r1 + 1)
  if (tail > 0) out += `<div class="spacer-row" style="height:${tail}px"></div>`
  if (win.r1 >= sheet.rowsCount - 1) {
    out += `<div class="row-add" data-action="add-row" title="${escapeHtml(t('table.addRow'))}" style="width:${ROW_HEAD_WIDTH}px;height:${ADD_SIZE}px">+</div>`
  }
  out += overlayHtml(ctx)
  return out + '</div>'
}
