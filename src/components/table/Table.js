import {ExcelComponent} from '@core/ExcelComponent'
import * as actions from '@/redux/actions'
import {ADD_SIZE, HEADER_HEIGHT, ROW_HEAD_WIDTH, sheetGeometry} from './geometry'
import {CHART_KEYS, cellCss, mergeIndex, renderGrid} from './render'
import {chartDataFromRange} from '@core/chart/data'
import {sparklineCells, sparklineFits, sparklineSvg} from '@core/chart/sparkline'
import {pivotFields, pivotItems, pivotLayout, pivotOutput} from '@core/pivot'
import {pivotLabels} from '@/i18n/pivotLabels'
import {SheetDisplay} from '@core/format/display'
import {colToLetters, lettersToCol} from '@core/formula'
import {translateFormula} from '@core/formula/refShift'
import {expandToMerges, findMerge} from '@/redux/sheetOps'
import {currentRegion, guessHeader} from '@/redux/rangeOps'
import {showContextMenu, closeContextMenu} from '@/components/context-menu/contextMenu'
import {promptDialog} from '@/components/dialog/promptDialog'
import {openFindDialog} from '@/components/dialog/findDialog'
import {changeDecimals, formatNumber, isDateFormat, isGeneral} from '@core/format/numfmt'
import {escapeHtml} from '@core/utils'
import {t} from '@/i18n'
import {assistKeydown, hideAssist, setAssistNames, updateAssist} from '@/components/formula/assist'
import {CondFormatter} from '@core/format/condFormat'
import {checkValue, findValidation, listItems} from '@core/format/validation'
import {columnValues, hiddenByFilter, isFilterActive} from '@core/format/filter'
import {compareValues} from '@core/formula/values'
import {quoteSheetName} from '@core/formula/refShift'
import {isValidName} from '@/redux/rootReducer'
import {choiceDialog} from '@/components/dialog/promptDialog'
import {
  cfKindDialog, cfManagerDialog, cfRuleDialog, customFilterDialog, defineNameDialog, describeRule, filterMenuOps,
  iconSetDialog, nameManagerDialog, noteDialog, pivotDialog, sparklineDialog, top10Dialog, validationDialog
} from '@/components/dialog/featureDialogs'
import {closeFilterPopup, openFilterPopup} from './filterPopup'
import {toast} from '@/components/dialog/toast'

const BUFFER_ROWS = 12
const BUFFER_COLS = 4
const POINT_CHARS = '=(,;+-*/^&<>:'
const MAX_STYLE_CELLS = 200000

const rect = (r1, c1, r2, c2) => ({
  r1: Math.min(r1, r2), c1: Math.min(c1, c2), r2: Math.max(r1, r2), c2: Math.max(c1, c2)
})

export function refText(r, c) {
  return colToLetters(c) + (r + 1)
}

function rangeText(g) {
  return g.r1 === g.r2 && g.c1 === g.c2
    ? refText(g.r1, g.c1)
    : `${refText(g.r1, g.c1)}:${refText(g.r2, g.c2)}`
}

function intersectsRange(a, b) {
  return a.r1 <= b.r2 && a.r2 >= b.r1 && a.c1 <= b.c2 && a.c2 >= b.c1
}

function parseId(id) {
  const i = id.indexOf(':')
  return [+id.slice(0, i), +id.slice(i + 1)]
}

/** Абсолютная ссылка на диапазон листа для имени: 'Лист 1'!$A$1:$B$5. */
export function absRef(sheetName, g) {
  const a = `$${colToLetters(g.c1)}$${g.r1 + 1}`
  const b = `$${colToLetters(g.c2)}$${g.r2 + 1}`
  return quoteSheetName(sheetName) + '!' + (a === b ? a : `${a}:${b}`)
}

/** Разбор ссылки имени "Лист!$A$1:$B$2" -> {sheet, range} (или null для формул/констант). */
export function parseAbsRef(ref) {
  const m = /^(?:'((?:[^']|'')+)'|([^'!]+))!\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$/.exec(String(ref).trim())
  if (!m) return null
  const sheet = (m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2])
  const r1 = +m[4] - 1
  const c1 = lettersToCol(m[3])
  const r2 = m[6] ? +m[6] - 1 : r1
  const c2 = m[5] ? lettersToCol(m[5]) : c1
  return {sheet, range: rect(r1, c1, r2, c2)}
}

/** Порядок строк [start..r2] по вычисленным значениям столбца (пустые в конце). */
function displayOrder(display, sheetIndex, start, r2, col, asc) {
  const rows = []
  for (let r = start; r <= r2; r++) rows.push(r)
  const keys = new Map(rows.map(r => {
    const v = display.cell(sheetIndex, r, col).value
    return [r, v === '' ? null : v]
  }))
  return rows.sort((a, b) => {
    const x = keys.get(a)
    const y = keys.get(b)
    if (x === null && y === null) return a - b
    if (x === null) return 1
    if (y === null) return -1
    let cmp = 0
    try {
      cmp = compareValues(x, y)
    } catch {
      cmp = 0
    }
    return (asc ? cmp : -cmp) || a - b
  })
}

export class Table extends ExcelComponent {
  static className = 'excel__table'

  constructor($root, options) {
    super($root, {
      name: 'Table',
      listeners: ['mousedown', 'dblclick', 'contextmenu', 'click', 'mouseover'],
      subscribe: ['sheets', 'activeSheet', 'names'],
      ...options
    })
  }

  prepare() {
    this.sel = {ar: 0, ac: 0, er: 0, ec: 0}
    this.mode = 'ready' // ready | enter | edit
    this.edit = null
    this.zoom = 1
    this.win = null
    this.clipboard = null
    this.cutRange = null
    this.point = null
    this.painter = null
    this.sheetSel = new Map() // выделение по листам
    this.activeInput = null
  }

  toHTML() {
    return `
      <div class="zoom-layer">
        <div class="grid-wrap"></div>
        <textarea class="cell-editor" data-ready="1" spellcheck="false" autocomplete="off"
                  aria-label="${escapeHtml(t('table.editorLabel'))}"></textarea>
        <div class="fill-preview"></div>
        <div class="resize-guide"></div>
        <div class="spill-outline"></div>
        <button type="button" class="dv-arrow" tabindex="-1" title="${escapeHtml(t('dv.pick'))}"><i class="material-icons">arrow_drop_down</i></button>
        <div class="dv-prompt"></div>
      </div>
      <div class="note-pop"></div>
    `
  }

  // ---------------- доступ к состоянию ----------------

  get state() {
    return this.store.getState()
  }

  get sheet() {
    const s = this.state
    return s.sheets[s.activeSheet]
  }

  get sheetIndex() {
    return this.state.activeSheet
  }

  refresh() {
    const s = this.state
    if (s.sheets !== this._sheetsRef || s.activeSheet !== this._activeRef || s.names !== this._namesRef) {
      this._sheetsRef = s.sheets
      this._activeRef = s.activeSheet
      this._namesRef = s.names
      this.display = new SheetDisplay(s.sheets, undefined, s.names)
      this.cf = new CondFormatter(this.sheet, this.sheetIndex, this.display)
      this.sparks = this.buildSparks()
      this.geo = sheetGeometry(this.sheet)
      this.merges = mergeIndex(this.sheet)
      setAssistNames(s.names || [])
    }
  }

  /** Спарклайны листа: "r:c" -> SVG (значения считаются по данным, в том числе с других листов). */
  buildSparks() {
    const groups = this.sheet.sparklines || []
    if (!groups.length) return null
    const map = new Map()
    for (const g of groups) {
      const src = g.source.sheet
        ? this.state.sheets.findIndex(s => s.name.toLowerCase() === g.source.sheet.toLowerCase())
        : this.sheetIndex
      if (src < 0) continue
      for (const cell of sparklineCells(g)) {
        const values = []
        const d = cell.data
        for (let r = d.r1; r <= d.r2; r++) {
          for (let c = d.c1; c <= d.c2; c++) {
            const v = this.display.cell(src, r, c).value
            values.push(typeof v === 'number' && isFinite(v) ? v : null)
          }
        }
        map.set(`${cell.r}:${cell.c}`, sparklineSvg(g, values))
      }
    }
    return map
  }

  // ---------------- сводные таблицы ----------------

  pivotAt(r, c) {
    return (this.sheet.pivots || []).find(p => p.area && r >= p.area.r1 && r <= p.area.r2 && c >= p.area.c1 && c <= p.area.c2)
  }

  /** Вывод сводной по текущим данным книги: {cells, styles, area} или null (нет листа-источника). */
  computePivot(pivot) {
    const display = new SheetDisplay(this.state.sheets, undefined, this.state.names)
    const src = this.state.sheets.findIndex(s => s.name.toLowerCase() === pivot.source.sheet.toLowerCase())
    if (src < 0) return null
    const read = (r, c) => display.cell(src, r, c)
    const {grid, names} = pivotLayout(pivot, read, pivotLabels())
    const g = pivot.source.range
    const values = pivot.values.filter(v => v.field <= g.c2 - g.c1)
    // формат значений — как у поля источника (у количества — общий)
    const numFmt = vi => {
      const v = values[vi]
      if (!v || v.agg === 'count') return undefined
      return display.formatAt(src, g.r1 + 1, g.c1 + v.field)
    }
    return {...pivotOutput(grid, pivot.at, numFmt), names}
  }

  /** Уникальные значения поля для фильтра отчёта; key — номер поля или «gПоле:единица» (группа дат). */
  pivotValues(sheetIdx, range, key) {
    const read = (r, c) => this.display.cell(sheetIdx, r, c)
    const base = {source: {sheet: '', range}, rows: [], cols: [], values: []}
    if (!String(key).startsWith('g')) return pivotItems(base, read, pivotLabels(), Number(key))
    const [f, by] = String(key).slice(1).split(':')
    const n = range.c2 - range.c1 + 1
    return pivotItems({...base, groups: [{field: Number(f), by}]}, read, pivotLabels(), n)
  }

  /** Поля источника с датами (первое непустое значение — число в формате даты). */
  pivotDateFields(sheetIdx, range) {
    const out = []
    for (let c = range.c1; c <= range.c2; c++) {
      for (let r = range.r1 + 1; r <= range.r2; r++) {
        const d = this.display.cell(sheetIdx, r, c)
        if (d.text === '') continue
        if (typeof d.value === 'number' && isDateFormat(this.display.formatAt(sheetIdx, r, c))) out.push(c - range.c1)
        break
      }
    }
    return out
  }

  async insertPivot() {
    let g = this.range
    if (g.r1 === g.r2 && g.c1 === g.c2) {
      // как в Excel: внутри таблицы-объекта — вся таблица, иначе диапазон фильтра или текущая область
      const {r1: r, c1: c} = g
      const inside = x => x && r >= x.r1 && r <= x.r2 && c >= x.c1 && c <= x.c2
      const tb = (this.sheet.tables || []).find(x => inside(x.range))
      const af = this.sheet.autoFilter
      g = tb ? tb.range : inside(af && af.range) ? af.range : currentRegion(this.sheet, r, c)
    }
    if (g.r1 === g.r2) {
      toast(t('pivot.needData'))
      return
    }
    const sheetIdx = this.sheetIndex
    const sheetName = this.sheet.name
    const fields = pivotFields(g, (r, c) => this.display.cell(sheetIdx, r, c))
    const res = await pivotDialog({
      fields, dateFields: this.pivotDateFields(sheetIdx, g),
      source: absRef(sheetName, g),
      valuesOf: f => this.pivotValues(sheetIdx, g, f)
    })
    this.focus()
    if (!res) return
    const src = parseAbsRef(res.source) || {sheet: sheetName, range: g}
    let at = {r: 2, c: 0}
    let target = sheetIdx
    if (res.dest === 'here') {
      const m = /^\$?([A-Za-z]{1,3})\$?(\d+)$/.exec(res.at.trim())
      at = m ? {r: +m[2] - 1, c: lettersToCol(m[1])} : {r: src.range.r1, c: src.range.c2 + 2}
    }
    const count = this.state.sheets.reduce((n, s) => n + (s.pivots || []).length, 0) + 1
    const pivot = {
      id: actions.genId('pvt'), name: `${t('pivot.short')}${count}`,
      source: src, at, rows: res.rows, cols: res.cols, values: res.values,
      ...(res.filters.length ? {filters: res.filters} : {}),
      ...(res.groups.length ? {groups: res.groups} : {})
    }
    if (res.dest === 'new') {
      this.$dispatch(actions.addSheet(t('pivot.sheetName')))
      target = this.state.activeSheet
    }
    this.placePivot(target, pivot)
  }

  placePivot(sheetIdx, pivot) {
    const out = this.computePivot(pivot)
    if (!out) {
      toast(t('pivot.noSource', {name: pivot.source.sheet}))
      return
    }
    // ширина по самому длинному тексту в столбце (≈7px на символ, жирный шире)
    const widths = {}
    for (const [id, raw] of Object.entries(out.cells)) {
      const c = Number(id.split(':')[1])
      const st = out.styles[id]
      const shown = typeof raw === 'string' && /^-?\d/.test(raw) && st && st.numFmt
        ? formatNumber(Number(raw), st.numFmt).text
        : String(raw).replace(/^'/, '')
      const w = Math.min(320, Math.max(64, Math.round(shown.length * (st && st.fontWeight ? 7.6 : 7) + 18)))
      if (!widths[c] || widths[c] < w) widths[c] = w
    }
    this.$dispatch(actions.upsertPivot(sheetIdx, {...pivot, area: out.area, names: out.names}, out.cells, out.styles, widths))
  }

  /** Обновить одну сводную или все сводные книги. */
  refreshPivots(only) {
    let n = 0
    this.state.sheets.forEach((s, i) => {
      for (const p of s.pivots || []) {
        if (only && p.id !== only.id) continue
        this.placePivot(i, p)
        n++
      }
    })
    if (!only) toast(n ? t('pivot.refreshed', {n}) : t('pivot.noneToRefresh'))
    this.focus()
  }

  async editPivot(pivot) {
    const src = this.state.sheets.findIndex(s => s.name.toLowerCase() === pivot.source.sheet.toLowerCase())
    if (src < 0) {
      toast(t('pivot.noSource', {name: pivot.source.sheet}))
      return
    }
    const g = pivot.source.range
    const fields = pivotFields(g, (r, c) => this.display.cell(src, r, c))
    const res = await pivotDialog({
      fields, edit: true, def: pivot, dateFields: this.pivotDateFields(src, g),
      source: absRef(pivot.source.sheet, g),
      valuesOf: f => this.pivotValues(src, g, f)
    })
    this.focus()
    if (!res) return
    const next = {...pivot, rows: res.rows, cols: res.cols, values: res.values}
    if (res.filters.length) next.filters = res.filters
    else delete next.filters
    if (res.groups.length) next.groups = res.groups
    else delete next.groups
    this.placePivot(this.sheetIndex, next)
  }

  /** Группа спарклайнов, в которую входит ячейка. */
  sparkGroupAt(r, c) {
    return (this.sheet.sparklines || []).find(g => r >= g.location.r1 && r <= g.location.r2 && c >= g.location.c1 && c <= g.location.c2)
  }

  /** Вставка спарклайнов: данные — выделение, места — столбец справа (или строка снизу). */
  async insertSparklines(type) {
    let g = this.range
    if (g.r1 === g.r2 && g.c1 === g.c2) g = currentRegion(this.sheet, g.r1, g.c1)
    const tall = g.r2 - g.r1 >= g.c2 - g.c1
    // место — первый свободный столбец справа (или строка снизу), как подсказывает Excel
    const free = (r1, c1, r2, c2) => {
      for (let r = r1; r <= r2; r++) for (let c = c1; c <= c2; c++) if (this.display.cell(this.sheetIndex, r, c).text !== '') return false
      return true
    }
    let loc
    if (tall || g.r1 === g.r2) {
      let c = g.c2 + 1
      while (c < g.c2 + 60 && !free(g.r1, c, g.r2, c)) c++
      loc = rect(g.r1, c, g.r2, c)
    } else {
      let r = g.r2 + 1
      while (r < g.r2 + 60 && !free(r, g.c1, r, g.c2)) r++
      loc = rect(r, g.c1, r, g.c2)
    }
    const res = await sparklineDialog({type, data: rangeText(g), location: rangeText(loc)})
    this.focus()
    if (!res) return
    const parse = text => {
      const m = /^(?:(?:'((?:[^']|'')+)'|([^'!]+))!)?\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$/.exec(String(text).trim())
      if (!m) return null
      const r1 = +m[4] - 1
      const c1 = lettersToCol(m[3])
      const sheet = m[1] !== undefined ? m[1].replace(/''/g, "'") : m[2]
      return {sheet, range: rect(r1, c1, m[6] ? +m[6] - 1 : r1, m[5] ? lettersToCol(m[5]) : c1)}
    }
    const src = parse(res.data)
    const at = parse(res.location)
    if (!src || !at || at.sheet || !sparklineFits(at.range, src.range)) {
      toast(t('spark.bad'))
      return
    }
    const sameSheet = !src.sheet || src.sheet.toLowerCase() === this.sheet.name.toLowerCase()
    const group = {
      id: actions.genId('spk'), type, location: at.range,
      source: sameSheet ? {range: src.range} : {sheet: src.sheet, range: src.range},
      color: res.color, negativeColor: '#D00000',
      ...(res.markers ? {markers: true} : {}), ...(res.highLow ? {highLow: true} : {})
    }
    // новые спарклайны заменяют старые в тех же ячейках
    const keep = (this.sheet.sparklines || []).filter(x => !intersectsRange(x.location, at.range))
    this.$dispatch(actions.setSparklines([...keep, group]))
  }

  clearSparklines() {
    const hit = this.sparkGroupAt(this.sel.ar, this.sel.ac)
    if (hit) this.$dispatch(actions.setSparklines((this.sheet.sparklines || []).filter(x => x !== hit)))
    this.focus()
  }

  /** Скрыта ли строка/столбец. */
  isHidden(axis, i) {
    const map = axis === 'row' ? this.sheet.hiddenRows : this.sheet.hiddenCols
    return !!(map && map[i])
  }

  freeze() {
    const f = this.sheet.freeze || {rows: 0, cols: 0}
    return {
      rows: Math.min(f.rows || 0, this.sheet.rowsCount),
      cols: Math.min(f.cols || 0, this.sheet.colsCount)
    }
  }

  get range() {
    const {ar, ac, er, ec} = this.sel
    return expandToMerges(this.sheet, rect(ar, ac, er, ec))
  }

  // ---------------- жизненный цикл ----------------

  init() {
    super.init()
    const root = this.$root.$el
    this.layer = root.querySelector('.zoom-layer')
    this.gridWrap = root.querySelector('.grid-wrap')
    this.ta = root.querySelector('.cell-editor')
    this.spillEl = root.querySelector('.spill-outline')
    this.dvArrow = root.querySelector('.dv-arrow')
    this.dvPrompt = root.querySelector('.dv-prompt')
    this.notePop = root.querySelector('.note-pop')
    this.fillPreview = root.querySelector('.fill-preview')
    this.guide = root.querySelector('.resize-guide')
    try {
      const z = parseFloat(localStorage.getItem('excel-zoom') || '1')
      if (z >= 0.5 && z <= 2) this.setZoom(z, false)
    } catch {
      // без сохранённого масштаба
    }

    this.onScroll = this.onScroll.bind(this)
    root.addEventListener('scroll', this.onScroll, {passive: true})
    this.onKeydownTa = this.onKeydownTa.bind(this)
    this.onInputTa = this.onInputTa.bind(this)
    this.ta.addEventListener('keydown', this.onKeydownTa)
    this.ta.addEventListener('input', this.onInputTa)
    const caretMoved = () => {
      if (this.mode !== 'ready') updateAssist(this.ta)
    }
    this.ta.addEventListener('keyup', e => {
      if (e.key.startsWith('Arrow') || e.key === 'Home' || e.key === 'End') caretMoved()
    })
    this.ta.addEventListener('click', caretMoved)
    this.ta.addEventListener('compositionstart', () => {
      if (this.mode === 'ready') this.beginTyping()
    })
    this.onCopy = this.onCopy.bind(this)
    this.onCut = this.onCut.bind(this)
    this.onPaste = this.onPaste.bind(this)
    document.addEventListener('copy', this.onCopy)
    document.addEventListener('cut', this.onCut)
    document.addEventListener('paste', this.onPaste)
    this.onResizeWin = () => this.render()
    window.addEventListener('resize', this.onResizeWin)

    this.$on('formula:focus', el => this.onFormulaFocus(el))
    this.$on('formula:input', text => this.onFormulaInput(text))
    this.$on('formula:commit', (key, shift) => this.commit(key === 'Tab' ? 'right' : 'down', shift))
    this.$on('formula:cancel', () => this.cancelEdit())
    this.$on('namebox:goto', text => this.gotoRef(text))
    this.$on('cmd', (name, arg) => this.command(name, arg))

    this.render()
    this.afterSelect(false)
    this.focus()
  }

  destroy() {
    this.$root.$el.removeEventListener('scroll', this.onScroll)
    document.removeEventListener('copy', this.onCopy)
    document.removeEventListener('cut', this.onCut)
    document.removeEventListener('paste', this.onPaste)
    window.removeEventListener('resize', this.onResizeWin)
    closeContextMenu()
    closeFilterPopup()
    super.destroy()
  }

  storeChanged(changes) {
    const prevSheet = this._activeRef
    this.refresh()
    if ('activeSheet' in changes && changes.activeSheet !== prevSheet) {
      // смена листа: запоминаем выделение и прокрутку, восстанавливаем для нового
      if (this.mode !== 'ready') this.cancelEdit()
      if (prevSheet !== undefined) {
        this.sheetSel.set(prevSheet, {
          sel: {...this.sel}, top: this.$root.$el.scrollTop, left: this.$root.$el.scrollLeft
        })
      }
      const saved = this.sheetSel.get(this.sheetIndex)
      this.sel = saved ? {...saved.sel} : {ar: 0, ac: 0, er: 0, ec: 0}
      this.$root.$el.scrollTop = saved ? saved.top : 0
      this.$root.$el.scrollLeft = saved ? saved.left : 0
      this.cutRange = null
    }
    this.clampSelection()
    this.render()
    this.afterSelect(false)
  }

  clampSelection() {
    const s = this.sheet
    const clamp = (v, max) => Math.max(0, Math.min(v, max - 1))
    this.sel = {
      ar: clamp(this.sel.ar, s.rowsCount), ac: clamp(this.sel.ac, s.colsCount),
      er: clamp(this.sel.er, s.rowsCount), ec: clamp(this.sel.ec, s.colsCount)
    }
  }

  focus() {
    if (this.ta && document.activeElement !== this.ta) {
      this.ta.focus({preventScroll: true})
    }
  }

  // ---------------- рендер ----------------

  computeWindow(buffer) {
    const el = this.$root.$el
    const z = this.zoom
    const {rows, cols} = this.geo
    const top = Math.max(0, el.scrollTop / z - HEADER_HEIGHT)
    const left = Math.max(0, el.scrollLeft / z - ROW_HEAD_WIDTH)
    const h = (el.clientHeight || 800) / z
    const w = (el.clientWidth || 1200) / z
    let r0 = rows.indexAt(top)
    let r1 = rows.indexAt(top + h)
    let c0 = cols.indexAt(left)
    let c1 = cols.indexAt(left + w)
    if (buffer) {
      r0 -= BUFFER_ROWS
      r1 += BUFFER_ROWS
      c0 -= BUFFER_COLS
      c1 += BUFFER_COLS
    }
    const s = this.sheet
    r0 = Math.max(0, r0)
    c0 = Math.max(0, c0)
    r1 = Math.min(s.rowsCount - 1, Math.max(r1, r0))
    c1 = Math.min(s.colsCount - 1, Math.max(c1, c0))
    // объединение, начинающееся выше/левее окна, должно отрисоваться целиком
    for (const m of s.merges || []) {
      if (m.r2 >= r0 && m.r1 <= r1 && m.c2 >= c0 && m.c1 <= c1) {
        r0 = Math.min(r0, m.r1)
        c0 = Math.min(c0, m.c1)
      }
    }
    return {r0, r1, c0, c1}
  }

  render() {
    if (!this.gridWrap) return
    this.refresh()
    const sheet = this.sheet
    const win = this.computeWindow(true)
    this.win = win
    const ctx = {
      sheet,
      sheetIndex: this.sheetIndex,
      display: this.display,
      geo: this.geo,
      win,
      freeze: this.freeze(),
      merges: this.merges,
      tables: sheet.tables || [],
      cf: this.cf,
      sparks: this.sparks,
      filter: sheet.autoFilter
        ? {...sheet.autoFilter, active: Object.keys(sheet.autoFilter.columns || {}).length > 0}
        : null,
      width: ROW_HEAD_WIDTH + this.geo.cols.total + ADD_SIZE,
      height: HEADER_HEIGHT + this.geo.rows.total + ADD_SIZE
    }
    try {
      this.gridWrap.innerHTML = renderGrid(ctx)
    } catch (e) {
      // одна битая ячейка не должна ронять весь лист
      this.gridWrap.innerHTML = `<div class="grid-error">${escapeHtml(String(e && e.message || e))}</div>`
    }
    this.paintSelection()
    this.positionEditor()
    this.paintOverlays()
  }

  onScroll() {
    closeContextMenu()
    if (this._raf) return
    this._raf = requestAnimationFrame(() => {
      this._raf = 0
      const need = this.computeWindow(false)
      const w = this.win
      if (!w || need.r0 < w.r0 || need.r1 > w.r1 || need.c0 < w.c0 || need.c1 > w.c1) {
        this.render()
      } else {
        this.positionEditor()
      }
    })
  }

  setZoom(z, rerender = true) {
    this.zoom = Math.max(0.5, Math.min(2, Math.round(z * 100) / 100))
    this.layer.style.zoom = String(this.zoom)
    try {
      localStorage.setItem('excel-zoom', String(this.zoom))
    } catch {
      // масштаб не запомнится
    }
    this.$emit('table:zoom', this.zoom)
    if (rerender) this.render()
  }

  // ---------------- выделение ----------------

  /** Делает ячейку активной (с привязкой к главной ячейке объединения). */
  setActive(r, c) {
    const m = findMerge(this.sheet, r, c)
    if (m) {
      r = m.r1
      c = m.c1
    }
    this.sel = {ar: r, ac: c, er: m ? m.r2 : r, ec: m ? m.c2 : c}
  }

  extendTo(r, c) {
    this.sel = {...this.sel, er: r, ec: c}
  }

  afterSelect(scroll = true) {
    if (scroll) this.ensureVisible(this.sel.er, this.sel.ec)
    this.paintSelection()
    this.positionEditor()
    this.emitSelection()
  }

  /** Прямоугольник диапазона в координатах слоя (как у редактора). */
  boxOf(g) {
    return {
      x: ROW_HEAD_WIDTH + this.geo.cols.offset(g.c1),
      y: HEADER_HEIGHT + this.geo.rows.offset(g.r1),
      w: this.geo.cols.span(g.c1, g.c2),
      h: this.geo.rows.span(g.r1, g.r2)
    }
  }

  /** Диапазон разлива, к которому относится активная ячейка (якорь или часть). */
  spillAt(r, c) {
    const ev = this.display.ev
    const raw = this.sheet.dataState[`${r}:${c}`]
    try {
      if (raw && raw.startsWith('=')) return ev.spillRangeOf(this.sheetIndex, r, c)
      if (raw) return null
      const a = ev.spillAnchorOf(this.sheetIndex, r, c)
      return a ? ev.spillRangeOf(this.sheetIndex, a.row, a.col) : null
    } catch {
      return null
    }
  }

  /** Рамка разлива, стрелка списка проверки данных и подсказка ввода. */
  paintOverlays() {
    if (!this.spillEl || !this.geo) return
    const {ar, ac} = this.sel
    const sp = this.spillAt(ar, ac)
    if (sp) {
      const b = this.boxOf(sp)
      Object.assign(this.spillEl.style, {display: 'block', left: b.x + 'px', top: b.y + 'px', width: b.w + 'px', height: b.h + 'px'})
    } else {
      this.spillEl.style.display = 'none'
    }
    const dv = this.mode === 'ready' ? findValidation(this.sheet, ar, ac) : null
    const m = findMerge(this.sheet, ar, ac)
    const cellBox = this.boxOf(m || {r1: ar, c1: ac, r2: ar, c2: ac})
    if (dv && dv.type === 'list') {
      Object.assign(this.dvArrow.style, {display: 'flex', left: cellBox.x + cellBox.w + 1 + 'px', top: cellBox.y + cellBox.h - 18 + 'px'})
    } else {
      this.dvArrow.style.display = 'none'
    }
    if (dv && dv.prompt) {
      this.dvPrompt.textContent = dv.prompt
      Object.assign(this.dvPrompt.style, {display: 'block', left: cellBox.x + 12 + 'px', top: cellBox.y + cellBox.h + 6 + 'px'})
    } else {
      this.dvPrompt.style.display = 'none'
    }
  }

  paintSelection() {
    const root = this.gridWrap
    if (!root || !this.geo) return
    const g = this.range
    const {ar, ac} = this.sel
    const single = g.r1 === g.r2 && g.c1 === g.c2 || (() => {
      const m = findMerge(this.sheet, g.r1, g.c1)
      return m && m.r1 === g.r1 && m.c1 === g.c1 && m.r2 === g.r2 && m.c2 === g.c2
    })()
    const cut = this.cutRange
    root.querySelectorAll('.cell').forEach(el => {
      const [r, c] = parseId(el.dataset.id)
      const m = this.merges.get(el.dataset.id)
      const r2 = m ? m.r2 : r
      const c2 = m ? m.c2 : c
      const inside = r >= g.r1 && r2 <= g.r2 && c >= g.c1 && c2 <= g.c2
      const cl = el.classList
      cl.toggle('in-sel', inside && !single && !(r === ar && c === ac))
      cl.toggle('active', r === ar && c === ac)
      cl.toggle('sel-t', inside && r === g.r1)
      cl.toggle('sel-b', inside && r2 === g.r2)
      cl.toggle('sel-l', inside && c === g.c1)
      cl.toggle('sel-r', inside && c2 === g.c2)
      cl.toggle('sel-corner', inside && r2 === g.r2 && c2 === g.c2)
      if (cut) {
        const inCut = r >= cut.r1 && r2 <= cut.r2 && c >= cut.c1 && c2 <= cut.c2
        cl.toggle('cut-t', inCut && r === cut.r1)
        cl.toggle('cut-b', inCut && r2 === cut.r2)
        cl.toggle('cut-l', inCut && c === cut.c1)
        cl.toggle('cut-r', inCut && c2 === cut.c2)
      } else if (cl.contains('cut-t') || cl.contains('cut-b') || cl.contains('cut-l') || cl.contains('cut-r')) {
        cl.remove('cut-t', 'cut-b', 'cut-l', 'cut-r')
      }
    })
    const full = (axis) => axis === 'col'
      ? g.r1 === 0 && g.r2 >= this.sheet.rowsCount - 1
      : g.c1 === 0 && g.c2 >= this.sheet.colsCount - 1
    root.querySelectorAll('[data-col-header]').forEach(el => {
      const c = +el.dataset.col
      el.classList.toggle('hl', c >= g.c1 && c <= g.c2)
      el.classList.toggle('hl-full', c >= g.c1 && c <= g.c2 && full('col'))
    })
    root.querySelectorAll('[data-row-header]').forEach(el => {
      const r = +el.dataset.row
      el.classList.toggle('hl', r >= g.r1 && r <= g.r2)
      el.classList.toggle('hl-full', r >= g.r1 && r <= g.r2 && full('row'))
    })
  }

  /** Имя, точно совпадающее с выделением (показывается в поле имени, как в Excel). */
  nameForRange(g) {
    for (const n of this.state.names || []) {
      const p = parseAbsRef(n.ref)
      if (p && p.sheet.toLowerCase() === this.sheet.name.toLowerCase() &&
        p.range.r1 === g.r1 && p.range.c1 === g.c1 && p.range.r2 === g.r2 && p.range.c2 === g.c2) {
        return n.name
      }
    }
    return null
  }

  emitSelection() {
    const {ar, ac} = this.sel
    const id = `${ar}:${ac}`
    const sheet = this.sheet
    const g = this.range
    let raw = sheet.dataState[id] ?? ''
    let ghost = false
    if (raw === '') {
      // ячейка разлива показывает формулу якоря серым, как в Excel
      const a = this.display.ev.spillAnchorOf(this.sheetIndex, ar, ac)
      if (a) {
        raw = sheet.dataState[`${a.row}:${a.col}`] ?? ''
        ghost = true
      }
    }
    this.paintOverlays()
    this.$emit('table:select', {
      ghost,
      filter: !!sheet.autoFilter,
      ref: this.nameForRange(g) || refText(ar, ac),
      range: g,
      rangeText: rangeText(g),
      raw,
      style: sheet.stylesState[id] || {},
      merged: !!findMerge(sheet, ar, ac),
      hideGrid: !!sheet.hideGrid,
      value: this.display.cell(this.sheetIndex, ar, ac).value
    })
    this.$emit('table:stats', this.stats(g))
  }

  /** Сумма/среднее/количество по выделению (строка состояния). */
  stats(g) {
    const area = (g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1)
    if (area < 2) return null
    const sheet = this.sheet
    let count = 0
    let numCount = 0
    let sum = 0
    let min = Infinity
    let max = -Infinity
    const hr = sheet.hiddenRows
    const hc = sheet.hiddenCols
    const visit = (r, c) => {
      if ((hr && hr[r]) || (hc && hc[c])) return // скрытые фильтром не считаются
      const raw = sheet.dataState[`${r}:${c}`]
      if (raw === undefined || raw === '') return
      count++
      const v = this.display.cell(this.sheetIndex, r, c).value
      if (typeof v === 'number') {
        numCount++
        sum += v
        if (v < min) min = v
        if (v > max) max = v
      }
    }
    if (area > 20000) {
      for (const id of Object.keys(sheet.dataState)) {
        const [r, c] = parseId(id)
        if (r >= g.r1 && r <= g.r2 && c >= g.c1 && c <= g.c2) visit(r, c)
      }
    } else {
      for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) visit(r, c)
    }
    const fmt = sheet.stylesState[`${this.sel.ar}:${this.sel.ac}`]?.numFmt
    return {count, numCount, sum, avg: numCount ? sum / numCount : 0, min, max, fmt}
  }

  ensureVisible(r, c) {
    const el = this.$root.$el
    const z = this.zoom
    const {rows, cols} = this.geo
    const f = this.freeze()
    const viewH = el.clientHeight / z
    const viewW = el.clientWidth / z
    let changed = false
    if (r >= f.rows) {
      const y = rows.offset(r) - rows.offset(f.rows)
      const bottom = HEADER_HEIGHT + rows.offset(r) + rows.size(r) - viewH + 16
      const st = el.scrollTop / z
      if (y < st) {
        el.scrollTop = y * z
        changed = true
      } else if (bottom > st) {
        el.scrollTop = bottom * z
        changed = true
      }
    }
    if (c >= f.cols) {
      const x = cols.offset(c) - cols.offset(f.cols)
      const right = ROW_HEAD_WIDTH + cols.offset(c) + cols.size(c) - viewW + 16
      const sl = el.scrollLeft / z
      if (x < sl) {
        el.scrollLeft = x * z
        changed = true
      } else if (right > sl) {
        el.scrollLeft = Math.min(x, right) * z
        changed = true
      }
    }
    if (changed) {
      const need = this.computeWindow(false)
      const w = this.win
      if (!w || need.r0 < w.r0 || need.r1 > w.r1 || need.c0 < w.c0 || need.c1 > w.c1) this.render()
    }
  }

  cellAt(clientX, clientY) {
    const el = document.elementFromPoint(clientX, clientY)
    const cell = el && el.closest && el.closest('.cell')
    if (!cell || !this.gridWrap.contains(cell)) return null
    return parseId(cell.dataset.id)
  }

  /** Ячейка под курсором с учётом выхода за край (для протяжки с автопрокруткой). */
  cellAtClamped(e) {
    const hit = this.cellAt(e.clientX, e.clientY)
    if (hit) return hit
    const box = this.$root.$el.getBoundingClientRect()
    const z = this.zoom
    const x = (Math.min(Math.max(e.clientX, box.left + 1), box.right - 1) - box.left + this.$root.$el.scrollLeft) / z - ROW_HEAD_WIDTH
    const y = (Math.min(Math.max(e.clientY, box.top + 1), box.bottom - 1) - box.top + this.$root.$el.scrollTop) / z - HEADER_HEIGHT
    return [this.geo.rows.indexAt(Math.max(0, y)), this.geo.cols.indexAt(Math.max(0, x))]
  }

  /** Автопрокрутка, пока курсор у края или за ним. */
  startAutoScroll(getEvent, onTick) {
    const el = this.$root.$el
    const timer = setInterval(() => {
      const e = getEvent()
      if (!e) return
      const b = el.getBoundingClientRect()
      let dx = 0
      let dy = 0
      if (e.clientY > b.bottom - 20) dy = 20
      else if (e.clientY < b.top + HEADER_HEIGHT * this.zoom + 4) dy = -20
      if (e.clientX > b.right - 20) dx = 20
      else if (e.clientX < b.left + ROW_HEAD_WIDTH * this.zoom + 4) dx = -20
      if (dx || dy) {
        el.scrollTop += dy
        el.scrollLeft += dx
        onTick(e)
      }
    }, 50)
    return () => clearInterval(timer)
  }

  // ---------------- редактор ----------------

  positionEditor() {
    if (!this.ta || !this.geo) return
    const pos = this.mode === 'ready' ? {r: this.sel.ar, c: this.sel.ac} : this.edit
    if (!pos) return
    const {r, c} = pos
    const el = this.$root.$el
    const z = this.zoom
    const f = this.freeze()
    const m = findMerge(this.sheet, r, c)
    let x = ROW_HEAD_WIDTH + this.geo.cols.offset(c)
    let y = HEADER_HEIGHT + this.geo.rows.offset(r)
    if (c < f.cols) x += el.scrollLeft / z
    if (r < f.rows) y += el.scrollTop / z
    const w = m ? this.geo.cols.span(m.c1, m.c2) : this.geo.cols.size(c)
    const h = m ? this.geo.rows.span(m.r1, m.r2) : this.geo.rows.size(r)
    const s = this.ta.style
    s.left = x + 'px'
    s.top = y + 'px'
    s.minWidth = w + 'px'
    s.minHeight = h + 'px'
    if (this.mode === 'ready') {
      s.width = w + 'px'
      s.height = h + 'px'
    } else {
      this.autosizeEditor(w, h)
    }
  }

  autosizeEditor(w, h) {
    const ta = this.ta
    const maxW = Math.max(w, (this.$root.$el.clientWidth / this.zoom) - 60)
    ta.style.width = w + 'px'
    ta.style.width = Math.min(maxW, Math.max(w, ta.scrollWidth + 6)) + 'px'
    ta.style.height = h + 'px'
    ta.style.height = Math.max(h, ta.scrollHeight) + 'px'
  }

  editorStyle(r, c) {
    const st = this.sheet.stylesState[`${r}:${c}`] || {}
    // тот же шрифт и выравнивание, что у ячейки, но без рамок и выравнивания по типу
    return cellCss({...st, border: undefined, verticalAlign: undefined}, {align: st.textAlign || 'left'})
  }

  /** Перейти в режим ввода/правки. */
  startEdit(mode, text, {focus = true, caretEnd = true} = {}) {
    const {ar, ac} = this.sel
    const raw = this.sheet.dataState[`${ar}:${ac}`] ?? ''
    this.mode = mode
    this.edit = {r: ar, c: ac, original: raw}
    this.point = null
    const ta = this.ta
    ta.dataset.ready = ''
    ta.style.cssText += ';' + this.editorStyle(ar, ac)
    ta.classList.add('open')
    if (text !== undefined) ta.value = text
    this.positionEditor()
    if (focus) {
      ta.focus({preventScroll: true})
      if (caretEnd) ta.setSelectionRange(ta.value.length, ta.value.length)
      this.activeInput = ta
    }
    this.$emit('editor:input', ta.value)
    this.$root.$el.classList.add('editing')
  }

  /** Первый напечатанный символ в режиме Готово — ввод с заменой содержимого. */
  beginTyping() {
    const text = this.ta.value
    this.startEdit('enter', text)
  }

  closeEditor() {
    this.mode = 'ready'
    this.edit = null
    this.point = null
    this.activeInput = null
    const ta = this.ta
    ta.value = ''
    ta.dataset.ready = '1'
    ta.classList.remove('open')
    ta.removeAttribute('style')
    this.$root.$el.classList.remove('editing')
    hideAssist()
    this.positionEditor()
  }

  cancelEdit() {
    if (this.mode === 'ready') return
    this.closeEditor()
    this.emitSelection()
    this.focus()
  }

  /** Завершить ввод и сдвинуть выделение (down/up/right/left/none). */
  commit(dir = 'down', reverse = false, fillSelection = false) {
    if (this.mode !== 'ready' && this.edit) {
      const value = this.ta.value
      const {r, c, original} = this.edit
      this.closeEditor()
      if (fillSelection) {
        this.fillSelectionWith(value, r, c)
      } else if (value !== original) {
        const dv = findValidation(this.sheet, r, c)
        if (dv && !checkValue(dv, value, this.display, this.sheetIndex, r, c, this.state.names)) {
          this.rejectEntry(dv, value, r, c, dir, reverse)
          return
        }
        this.writeCell(r, c, value)
      }
    }
    if (dir !== 'none' && !fillSelection) {
      const dirs = {down: [1, 0], up: [-1, 0], right: [0, 1], left: [0, -1]}
      const [dr, dc] = dirs[dir] || [0, 0]
      this.moveInSelection(reverse ? -dr : dr, reverse ? -dc : dc)
    }
    this.focus()
  }

  writeCell(r, c, value) {
    const id = `${r}:${c}`
    const st = this.sheet.stylesState[id]
    const numFmt = value.startsWith('=') && isGeneral(st?.numFmt)
      ? this.display.formatForFormula(value, this.sheetIndex)
      : undefined
    this.$dispatch(actions.changeText({id, value, numFmt}))
  }

  /** Ввод не прошёл проверку данных: стоп / предупреждение / сообщение (как в Excel). */
  async rejectEntry(dv, value, r, c, dir, reverse) {
    const style = dv.errorStyle || 'stop'
    const title = dv.errorTitle || t('dv.errorDefaultTitle')
    const text = dv.error || t('dv.errorDefault')
    let accept = false
    if (style === 'stop') {
      const ans = await choiceDialog(title, text, [
        {label: t('dialog.cancel'), value: 'cancel'},
        {label: t('dv.retry'), value: 'retry', primary: true}
      ])
      if (ans === 'retry') {
        this.setActive(r, c)
        this.afterSelect(false)
        this.startEdit('edit', value)
        return
      }
    } else if (style === 'warning') {
      const ans = await choiceDialog(title, text + '\n' + t('dv.continue'), [
        {label: t('dialog.cancel'), value: 'cancel'},
        {label: t('dv.no'), value: 'no'},
        {label: t('dv.yes'), value: 'yes', primary: true}
      ])
      if (ans === 'no') {
        this.setActive(r, c)
        this.afterSelect(false)
        this.startEdit('edit', value)
        return
      }
      accept = ans === 'yes'
    } else {
      accept = (await choiceDialog(title, text, [
        {label: t('dialog.cancel'), value: 'cancel'},
        {label: t('dialog.ok'), value: 'ok', primary: true}
      ])) === 'ok'
    }
    if (accept) {
      this.writeCell(r, c, value)
      const dirs = {down: [1, 0], up: [-1, 0], right: [0, 1], left: [0, -1]}
      const [dr, dc] = dirs[dir] || [0, 0]
      if (dr || dc) this.moveInSelection(reverse ? -dr : dr, reverse ? -dc : dc)
    }
    this.focus()
  }

  /** Alt+↓: список проверки данных или фильтр в шапке. */
  openDropdown() {
    const {ar, ac} = this.sel
    const af = this.sheet.autoFilter
    if (af && ar === af.range.r1 && ac >= af.range.c1 && ac <= af.range.c2) {
      const btn = this.gridWrap.querySelector(`[data-filter-col="${ac}"]`)
      if (btn) this.openFilter(ac, btn)
      return
    }
    const dv = findValidation(this.sheet, ar, ac)
    if (dv && dv.type === 'list') this.openList(dv)
  }

  /** Выпадающий список значений проверки данных под ячейкой. */
  openList(dv) {
    const {ar, ac} = this.sel
    const items = listItems(dv, this.display, this.sheetIndex, ar, ac)
    const b = this.dvArrow.getBoundingClientRect()
    const cell = this.gridWrap.querySelector(`.cell[data-id="${ar}:${ac}"]`)
    const x = cell ? cell.getBoundingClientRect().left : b.left - 100
    const current = this.display.cell(this.sheetIndex, ar, ac).text
    showContextMenu(x, b.bottom + 1, items.length
      ? items.map(it => ({
          label: escapeHtml(it),
          checked: it === current,
          onClick: () => {
            this.writeCell(ar, ac, it)
            this.focus()
          }
        }))
      : [{label: escapeHtml(t('dv.emptyList')), onClick: () => this.focus()}])
  }

  // ---------------- автофильтр ----------------

  /** Цвета ячейки для фильтра по цвету: заливка и шрифт с учётом условного форматирования. */
  cellColors(r, c) {
    const st = this.sheet.stylesState[`${r}:${c}`] || {}
    const cf = this.cf && this.cf.active ? this.cf.cell(r, c) : null
    const norm = (v, def) => (v ? String(v).toUpperCase() : def)
    return {
      fill: norm((cf && cf.style && cf.style.backgroundColor) || st.backgroundColor, 'none'),
      font: norm((cf && cf.style && cf.style.color) || st.color, '#000000')
    }
  }

  openFilter(col, btn) {
    const af = this.sheet.autoFilter
    if (!af) return
    const g = af.range
    const values = columnValues(this.display, this.sheetIndex, g, col)
    const cur = af.columns[col]
    const head = this.display.cell(this.sheetIndex, g.r1, col).text || colToLetters(col)
    // тип столбца — по большинству значений: даты, числа или текст
    const count = pred => values.filter(pred).reduce((s, v) => s + v.count, 0)
    const dates = count(v => !!v.date)
    const nums = count(v => v.num !== null)
    const texts = count(v => v.num === null && v.text !== '')
    const kind = dates > texts && dates >= nums / 2 ? 'date' : nums > texts ? 'number' : 'text'
    const ops = kind === 'text' ? filterMenuOps('text') : [...filterMenuOps('number'), 'top10', 'aboveAverage', 'belowAverage']
    // цвета столбца для «Фильтра по цвету»
    const fills = new Set()
    const fonts = new Set()
    for (let r = g.r1 + 1; r <= g.r2; r++) {
      const cc = this.cellColors(r, col)
      fills.add(cc.fill)
      fonts.add(cc.font)
    }
    // отмечены значения строк, которые проходят текущий отбор столбца
    let allowed = null
    if (cur && cur.values && !cur.dates) allowed = new Set(cur.values)
    else if (isFilterActive(cur)) {
      const hidden = new Set(hiddenByFilter(this.display, this.sheetIndex, g, {[col]: cur}, (r, c) => this.cellColors(r, c)))
      allowed = new Set()
      for (let r = g.r1 + 1; r <= g.r2; r++) if (!hidden.has(r)) allowed.add(this.display.cell(this.sheetIndex, r, col).text)
    }
    const apply = f => {
      const columns = {...this.sheet.autoFilter.columns}
      if (f) columns[col] = f
      else delete columns[col]
      this.applyFilterColumns(columns)
      this.focus()
    }
    openFilterPopup(btn, {
      title: head,
      values,
      kind,
      ops,
      custom: !!(cur && (cur.custom || cur.top10 || cur.dynamic)),
      active: isFilterActive(cur),
      allowed,
      colors: {fill: [...fills], font: [...fonts]},
      color: cur && cur.color ? cur.color : null,
      onColor: color => apply({color}),
      onCustom: async op => {
        if (op === 'aboveAverage' || op === 'belowAverage') return apply({dynamic: op})
        if (op === 'top10') {
          const res = await top10Dialog(cur && cur.top10)
          if (res) apply({top10: res})
          else this.focus()
          return
        }
        const custom = cur && cur.custom && cur.custom.items.length ? cur.custom : null
        const res = await customFilterDialog({title: head, kind: kind === 'text' ? 'text' : 'number', op: op || undefined, current: op ? null : custom})
        if (res) apply({custom: res})
        else this.focus()
      },
      onSort: asc => {
        const order = displayOrder(this.display, this.sheetIndex, g.r1 + 1, g.r2, col, asc)
        this.$dispatch(actions.sortRange({range: g, col, asc, header: true, order}))
        this.reapplyFilter()
        this.focus()
      },
      onApply: (list, dateGroups) => {
        if (!list && !dateGroups) return apply(null)
        const f = {}
        if (list && (list.length || !dateGroups || !dateGroups.length)) f.values = list
        if (dateGroups && dateGroups.length) f.dates = dateGroups
        apply(f)
      }
    })
  }

  applyFilterColumns(columns) {
    const af = this.sheet.autoFilter
    if (!af) return
    const hidden = hiddenByFilter(this.display, this.sheetIndex, af.range, columns, (r, c) => this.cellColors(r, c))
    this.$dispatch(actions.applyFilter({columns, hidden}))
    // активная ячейка не должна остаться в скрытой строке
    if (this.isHidden('row', this.sel.ar)) {
      this.setActive(af.range.r1, this.sel.ac)
    }
    this.afterSelect(false)
  }

  reapplyFilter() {
    const af = this.sheet.autoFilter
    if (af) this.applyFilterColumns(af.columns)
  }

  toggleFilter() {
    const s = this.sheet
    if (s.autoFilter) {
      this.$dispatch(actions.setAutoFilter(null))
      return
    }
    let g = this.range
    if (g.r1 === g.r2 && g.c1 === g.c2) g = currentRegion(s, g.r1, g.c1)
    if (g.r1 === g.r2) {
      toast(t('filter.needData'))
      return
    }
    this.$dispatch(actions.setAutoFilter(g))
  }

  // ---------------- примечания ----------------

  async editNote() {
    const {ar, ac} = this.sel
    const id = `${ar}:${ac}`
    const cur = (this.sheet.comments || {})[id] || ''
    const text = await noteDialog(t(cur ? 'note.edit' : 'note.add', {cell: refText(ar, ac)}), cur)
    if (text !== null) this.$dispatch(actions.setComment({id, text: text.trim() ? text : null}))
    this.focus()
  }

  onMouseover(event) {
    const cell = event.target.closest && event.target.closest('.cell.has-note')
    const pop = this.notePop
    if (!pop) return
    if (!cell) {
      pop.style.display = 'none'
      return
    }
    const text = (this.sheet.comments || {})[cell.dataset.id]
    if (!text) return
    const b = cell.getBoundingClientRect()
    pop.textContent = text
    pop.style.display = 'block'
    pop.style.left = Math.min(b.right + 8, window.innerWidth - 260) + 'px'
    pop.style.top = Math.max(4, b.top - 4) + 'px'
  }

  // ---------------- проверка данных, условное форматирование, имена ----------------

  async editValidation() {
    const g = this.range
    const cur = findValidation(this.sheet, this.sel.ar, this.sel.ac)
    const res = await validationDialog(cur)
    if (res === 'clear') this.$dispatch(actions.setValidation({range: g, rule: null}))
    else if (res) this.$dispatch(actions.setValidation({range: g, rule: res.rule}))
    this.focus()
  }

  async addCf(kind, arg) {
    const g = this.range
    let rule = null
    if (kind === 'dataBar') rule = {type: 'dataBar', color: arg}
    else if (kind === 'colorScale') rule = {type: 'colorScale', colors: arg}
    else if (kind === 'iconSet') rule = {type: 'iconSet', set: arg}
    else if (kind === 'iconSetCustom') rule = await iconSetDialog()
    else if (kind === 'aboveAverage' || kind === 'belowAverage') {
      rule = {type: 'aboveAverage', below: kind === 'belowAverage', style: {backgroundColor: '#FFC7CE', color: '#9C0006'}}
    } else if (kind === 'blanks') {
      rule = {type: 'blanks', style: {backgroundColor: '#FFEB9C'}}
    } else {
      const v = this.display.cell(this.sheetIndex, this.sel.ar, this.sel.ac)
      const sample = typeof v.value === 'number' ? String(v.value) : v.text
      rule = await cfRuleDialog(kind, {a: kind === 'between' ? '' : sample})
    }
    if (rule) this.$dispatch(actions.addCondFormat(g, rule))
    this.focus()
  }

  /** Правило по типу из «Создать правило» (диапазон — выделение). */
  async newCfRule(kind) {
    if (kind === 'iconSet') return iconSetDialog()
    if (kind === 'dataBar' || kind === 'colorScale') return cfRuleDialog(kind)
    const v = this.display.cell(this.sheetIndex, this.sel.ar, this.sel.ac)
    const sample = typeof v.value === 'number' ? String(v.value) : v.text
    return cfRuleDialog(kind, {a: ['between', 'formula', 'duplicate'].includes(kind) ? '' : sample})
  }

  /** Редактор существующего правила: Promise<rule|null>. */
  editCfRule(rule) {
    const style = rule.style
    switch (rule.type) {
      case 'cellIs':
        return cfRuleDialog(rule.operator, {a: rule.formula1, b: rule.formula2, style})
      case 'containsText':
        return cfRuleDialog('text', {a: rule.text, style, rule, title: describeRule(rule)})
      case 'top10': {
        const kind = (rule.bottom ? 'bottom' : 'top') + (rule.percent ? 'Pct' : '')
        return cfRuleDialog(kind, {a: String(rule.rank), style})
      }
      case 'duplicateValues':
        return cfRuleDialog('duplicate', {mode: rule.unique ? 'uniq' : 'dup', style})
      case 'expression':
        return cfRuleDialog('formula', {a: rule.formula, style})
      case 'aboveAverage':
        return cfRuleDialog(rule.below ? 'belowAverage' : 'aboveAverage', {style})
      case 'blanks':
        return cfRuleDialog('blanks', {style, rule, title: describeRule(rule)})
      case 'dataBar':
        return cfRuleDialog('dataBar', {a: rule.color, b: rule.negativeColor})
      case 'colorScale':
        return cfRuleDialog('colorScale', {colors: rule.colors})
      case 'iconSet':
        return iconSetDialog(rule)
      default:
        return Promise.resolve(null)
    }
  }

  /** «Управление правилами»: список, порядок, диапазоны, правка, удаление, создание. */
  async manageCf() {
    const g = this.range
    const hits = r => r.r1 <= g.r2 && r.r2 >= g.r1 && r.c1 <= g.c2 && r.c2 >= g.c1
    let list = this.sheet.condFormats || []
    let scope = list.some(cf => hits(cf.range)) || !list.length ? 'selection' : 'sheet'
    let focus
    for (;;) {
      const res = await cfManagerDialog({
        rules: list, scope, focus,
        inSel: cf => hits(cf.range),
        rangeText,
        parseRange: text => {
          const m = /^\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$/.exec(String(text).trim())
          if (!m) return null
          const r1 = +m[2] - 1
          const c1 = lettersToCol(m[1])
          return rect(r1, c1, m[4] ? +m[4] - 1 : r1, m[3] ? lettersToCol(m[3]) : c1)
        }
      })
      if (!res) break
      list = res.list
      scope = res.scope || scope
      if (res.edit !== undefined) {
        const rule = await this.editCfRule(list[res.edit].rule)
        if (rule) list = list.map((cf, i) => (i === res.edit ? {...cf, rule} : cf))
        focus = res.edit
        continue
      }
      if (res.add) {
        const kind = await cfKindDialog()
        const rule = kind ? await this.newCfRule(kind) : null
        if (rule) {
          // новое правило — с наивысшим приоритетом, как в Excel
          list = [{id: actions.genId('cf'), range: g, rule}, ...list]
          focus = 0
        }
        continue
      }
      this.$dispatch(actions.setCondFormats(list))
      break
    }
    this.focus()
  }

  async defineName() {
    const g = this.range
    const head = this.display.cell(this.sheetIndex, g.r1, g.c1).text
    const guess = head && isValidName(head.replace(/\s+/g, '_')) ? head.replace(/\s+/g, '_') : ''
    const res = await defineNameDialog(guess, absRef(this.sheet.name, g))
    if (res) {
      if (!isValidName(res.name)) {
        toast(t('names.invalid', {name: res.name}))
      } else {
        const names = (this.state.names || []).filter(n => n.name.toLowerCase() !== res.name.toLowerCase())
        this.$dispatch(actions.setNames([...names, res]))
      }
    }
    this.focus()
  }

  async manageNames() {
    const list = await nameManagerDialog(this.state.names || [], absRef(this.sheet.name, this.range))
    if (list) {
      const bad = list.filter(n => !isValidName(n.name))
      if (bad.length) toast(t('names.invalid', {name: bad.map(n => n.name).join(', ')}))
      this.$dispatch(actions.setNames(list))
    }
    this.focus()
  }

  fillSelectionWith(value, r0, c0) {
    const g = this.range
    const cells = {}
    for (let r = g.r1; r <= g.r2; r++) {
      for (let c = g.c1; c <= g.c2; c++) {
        cells[`${r}:${c}`] = value === '' ? null : translateFormula(value, r - r0, c - c0)
      }
    }
    this.$dispatch(actions.setCells({cells}))
  }

  onFormulaFocus(el) {
    if (this.mode === 'ready') {
      const raw = this.sheet.dataState[`${this.sel.ar}:${this.sel.ac}`] ?? ''
      this.startEdit('edit', raw, {focus: false})
    }
    this.activeInput = el
  }

  onFormulaInput(text) {
    if (this.mode === 'ready') {
      this.startEdit('edit', text, {focus: false})
    }
    this.ta.value = text
    this.point = null
    const {r, c} = this.edit
    const m = findMerge(this.sheet, r, c)
    this.autosizeEditor(
        m ? this.geo.cols.span(m.c1, m.c2) : this.geo.cols.size(c),
        m ? this.geo.rows.span(m.r1, m.r2) : this.geo.rows.size(r))
  }

  onInputTa() {
    if (this.mode === 'ready') {
      if (this.ta.value !== '') this.beginTyping()
      return
    }
    this.point = null
    this.positionEditor()
    this.$emit('editor:input', this.ta.value)
    updateAssist(this.ta)
  }

  // ---------------- point mode: клик по ячейке вставляет ссылку в формулу ----------------

  canPoint() {
    const input = this.activeInput
    if (this.mode === 'ready' || !input) return false
    const v = input.value
    if (!v.startsWith('=')) return false
    const pos = input.selectionStart
    if (this.point && pos === this.point.end) return true
    const before = v.slice(0, pos).replace(/\s+$/, '')
    return before.length > 0 && POINT_CHARS.includes(before[before.length - 1])
  }

  insertRef(text) {
    const input = this.activeInput
    const v = input.value
    let start
    let end
    if (this.point && input.selectionStart === this.point.end) {
      start = this.point.start
      end = this.point.end
    } else {
      start = input.selectionStart
      end = input.selectionEnd
    }
    input.value = v.slice(0, start) + text + v.slice(end)
    const caret = start + text.length
    input.setSelectionRange(caret, caret)
    this.point = {start, end: caret}
    if (input === this.ta) {
      this.positionEditor()
      this.$emit('editor:input', input.value)
    } else {
      this.ta.value = input.value
      this.$emit('editor:input', input.value)
    }
  }

  startPointDrag(r, c, e) {
    e.preventDefault()
    const anchor = [r, c]
    this.insertRef(refText(r, c))
    let last = e
    const update = ev => {
      const hit = this.cellAtClamped(ev)
      if (!hit) return
      const g = rect(anchor[0], anchor[1], hit[0], hit[1])
      this.insertRef(rangeText(g))
    }
    const onMove = ev => {
      last = ev
      update(ev)
    }
    const stop = this.startAutoScroll(() => last, update)
    const onUp = () => {
      stop()
      document.removeEventListener('mousemove', onMove)
      document.removeEventListener('mouseup', onUp)
      this.activeInput && this.activeInput.focus()
    }
    document.addEventListener('mousemove', onMove)
    document.addEventListener('mouseup', onUp)
  }

  /** F4: A1 -> $A$1 -> A$1 -> $A1 -> A1 у ссылки под курсором. */
  toggleAbsolute() {
    const input = this.activeInput || this.ta
    const v = input.value
    const pos = input.selectionStart
    const re = /\$?[A-Za-z]{1,3}\$?\d+/g
    let m
    while ((m = re.exec(v))) {
      if (pos >= m.index && pos <= m.index + m[0].length) {
        const ref = m[0]
        const p = /^(\$?)([A-Za-z]+)(\$?)(\d+)$/.exec(ref)
        const state = (p[1] ? 2 : 0) + (p[3] ? 1 : 0)
        const next = {0: [1, 1], 3: [0, 1], 1: [1, 0], 2: [0, 0]}[state]
        const out = (next[0] ? '$' : '') + p[2] + (next[1] ? '$' : '') + p[4]
        input.value = v.slice(0, m.index) + out + v.slice(m.index + ref.length)
        const caret = m.index + out.length
        input.setSelectionRange(caret, caret)
        this.$emit('editor:input', input.value)
        return
      }
    }
  }

  // ---------------- навигация ----------------

  /** Сдвиг на шаг с пропуском скрытых строк/столбцов. */
  stepVisible(r, c, dr, dc) {
    const s = this.sheet
    const clampR = v => Math.max(0, Math.min(s.rowsCount - 1, v))
    const clampC = v => Math.max(0, Math.min(s.colsCount - 1, v))
    let nr = clampR(r + dr)
    let nc = clampC(c + dc)
    const sr = Math.sign(dr)
    const sc = Math.sign(dc)
    while (sr && this.isHidden('row', nr) && nr + sr >= 0 && nr + sr < s.rowsCount) nr += sr
    while (sc && this.isHidden('col', nc) && nc + sc >= 0 && nc + sc < s.colsCount) nc += sc
    if (this.isHidden('row', nr)) nr = r
    if (this.isHidden('col', nc)) nc = c
    return [nr, nc]
  }

  move(dr, dc, extend) {
    const s = this.sheet
    if (extend) {
      const [er, ec] = this.stepVisible(this.sel.er, this.sel.ec, dr, dc)
      this.extendTo(er, ec)
    } else {
      let {ar: r, ac: c} = this.sel
      const m = findMerge(s, r, c)
      if (m) {
        if (dr > 0) r = m.r2
        if (dc > 0) c = m.c2
      }
      ;[r, c] = this.stepVisible(r, c, dr, dc)
      this.setActive(r, c)
    }
    this.afterSelect()
  }

  /** Enter/Tab внутри многоячеечного выделения ходят по нему, как в Excel. */
  moveInSelection(dr, dc) {
    const g = this.range
    const multi = g.r1 !== g.r2 || g.c1 !== g.c2
    const m = findMerge(this.sheet, g.r1, g.c1)
    const isMerge = m && m.r1 === g.r1 && m.c1 === g.c1 && m.r2 === g.r2 && m.c2 === g.c2
    if (!multi || isMerge) {
      this.move(dr, dc, false)
      return
    }
    let {ar: r, ac: c} = this.sel
    if (dr) {
      r += dr
      if (r > g.r2) { r = g.r1; c = c + 1 > g.c2 ? g.c1 : c + 1 }
      if (r < g.r1) { r = g.r2; c = c - 1 < g.c1 ? g.c2 : c - 1 }
    } else {
      c += dc
      if (c > g.c2) { c = g.c1; r = r + 1 > g.r2 ? g.r1 : r + 1 }
      if (c < g.c1) { c = g.c2; r = r - 1 < g.r1 ? g.r2 : r - 1 }
    }
    this.sel = {...this.sel, ar: r, ac: c}
    this.afterSelect()
  }

  /** Ctrl+стрелка: к краю блока данных. */
  jump(dr, dc, extend) {
    const s = this.sheet
    const has = (r, c) => !!s.dataState[`${r}:${c}`]
    let r = extend ? this.sel.er : this.sel.ar
    let c = extend ? this.sel.ec : this.sel.ac
    const maxR = s.rowsCount - 1
    const maxC = s.colsCount - 1
    const inside = (rr, cc) => rr >= 0 && cc >= 0 && rr <= maxR && cc <= maxC
    const startFilled = has(r, c)
    const nextFilled = inside(r + dr, c + dc) && has(r + dr, c + dc)
    if (startFilled && nextFilled) {
      while (inside(r + dr, c + dc) && has(r + dr, c + dc)) { r += dr; c += dc }
    } else {
      r += dr
      c += dc
      while (inside(r, c) && !has(r, c) && inside(r + dr, c + dc)) { r += dr; c += dc }
    }
    r = Math.max(0, Math.min(maxR, r))
    c = Math.max(0, Math.min(maxC, c))
    if (extend) this.extendTo(r, c)
    else this.setActive(r, c)
    this.afterSelect()
  }

  lastUsedCell() {
    let r = 0
    let c = 0
    for (const id of Object.keys(this.sheet.dataState)) {
      const [rr, cc] = parseId(id)
      if (rr > r) r = rr
      if (cc > c) c = cc
    }
    return [r, c]
  }

  selectAll() {
    const s = this.sheet
    // первый Ctrl+A — текущая область, второй — весь лист (как в Excel)
    const {ar, ac} = this.sel
    const reg = currentRegion(s, ar, ac)
    const g = this.range
    const isReg = g.r1 === reg.r1 && g.c1 === reg.c1 && g.r2 === reg.r2 && g.c2 === reg.c2
    const hasData = !!s.dataState[`${ar}:${ac}`]
    if (hasData && !isReg && (reg.r1 !== reg.r2 || reg.c1 !== reg.c2)) {
      this.sel = {ar: reg.r1, ac: reg.c1, er: reg.r2, ec: reg.c2}
    } else {
      this.sel = {ar: 0, ac: 0, er: s.rowsCount - 1, ec: s.colsCount - 1}
    }
    this.afterSelect(false)
  }

  gotoRef(text) {
    let v = String(text || '').trim()
    const named = (this.state.names || []).find(n => n.name.toLowerCase() === v.toLowerCase())
    if (named) {
      const p = parseAbsRef(named.ref)
      if (p) v = `${quoteSheetName(p.sheet)}!${rangeText(p.range)}`
    }
    let m = /^(?:(.+)!)?\$?([A-Za-z]{1,3})\$?(\d+)(?::\$?([A-Za-z]{1,3})\$?(\d+))?$/.exec(v)
    if (!m) {
      if (!named && isValidName(v)) {
        // как в Excel: новое имя в поле имени задаёт имя выделенному диапазону
        const names = [...(this.state.names || []), {name: v, ref: absRef(this.sheet.name, this.range)}]
        this.$dispatch(actions.setNames(names))
        toast(t('names.created', {name: v}))
      }
      this.emitSelection()
      this.focus()
      return
    }
    if (m[1]) {
      const name = m[1].replace(/^'|'$/g, '').toLowerCase()
      const idx = this.state.sheets.findIndex(s => s.name.toLowerCase() === name)
      if (idx >= 0 && idx !== this.sheetIndex) {
        this.$dispatch(actions.setActiveSheet(idx))
      }
    }
    const r1 = +m[3] - 1
    const c1 = lettersToCol(m[2])
    const r2 = m[5] ? +m[5] - 1 : r1
    const c2 = m[4] ? lettersToCol(m[4]) : c1
    const s = this.sheet
    if (Math.max(r1, r2) >= s.rowsCount || Math.max(c1, c2) >= s.colsCount) {
      this.$dispatch(actions.tableGrow({axis: 'row', count: Math.max(0, Math.max(r1, r2) + 1 - s.rowsCount)}))
      if (Math.max(c1, c2) >= this.sheet.colsCount) {
        this.$dispatch(actions.tableGrow({axis: 'col', count: Math.max(c1, c2) + 1 - this.sheet.colsCount}))
      }
    }
    this.sel = {ar: r1, ac: c1, er: r2, ec: c2}
    this.ensureVisible(r1, c1)
    this.afterSelect(false)
    this.focus()
  }

  // ---------------- клавиатура ----------------

  onKeydownTa(e) {
    if (this.mode !== 'ready') {
      this.editKeydown(e)
      return
    }
    const ctrl = e.ctrlKey || e.metaKey
    const k = e.key
    const arrows = {ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1]}
    if (k === 'ArrowDown' && e.altKey) {
      e.preventDefault()
      this.openDropdown()
      return
    }
    if (arrows[k]) {
      e.preventDefault()
      const [dr, dc] = arrows[k]
      if (ctrl) this.jump(dr, dc, e.shiftKey)
      else this.move(dr, dc, e.shiftKey)
      return
    }
    if (ctrl && !e.altKey) {
      const key = k.toLowerCase()
      const code = e.code
      const map = {
        KeyB: () => this.toggleStyle('fontWeight', 'bold'),
        KeyI: () => this.toggleStyle('fontStyle', 'italic'),
        KeyU: () => this.toggleDecoration('underline'),
        Digit5: () => this.toggleDecoration('line-through'),
        KeyA: () => this.selectAll(),
        KeyD: () => this.fillDirection('down'),
        KeyR: () => this.fillDirection('right'),
        KeyF: () => this.openFind(false),
        KeyH: () => this.openFind(true),
        Semicolon: () => this.insertNow(e.shiftKey),
        Space: () => this.selectWhole('col'),
        KeyL: () => (e.shiftKey ? this.command('filter') : null),
        Digit9: () => this.command(e.shiftKey ? 'unhideRows' : 'hideRows'),
        Digit0: () => this.command(e.shiftKey ? 'unhideCols' : 'hideCols'),
        F3: () => this.command('nameManager')
      }
      const fn = map[code] || (key === ';' ? map.Semicolon : null)
      if (fn && !(code === 'KeyL' && !e.shiftKey)) {
        e.preventDefault()
        fn()
        return
      }
      if (k === 'Home') {
        e.preventDefault()
        this.setActive(0, 0)
        this.afterSelect()
        return
      }
      if (k === 'End') {
        e.preventDefault()
        const [r, c] = this.lastUsedCell()
        this.setActive(r, c)
        this.afterSelect()
        return
      }
      return
    }
    switch (k) {
      case 'Enter':
        e.preventDefault()
        this.moveInSelection(e.shiftKey ? -1 : 1, 0)
        break
      case 'Tab':
        e.preventDefault()
        this.moveInSelection(0, e.shiftKey ? -1 : 1)
        break
      case 'F2':
        e.preventDefault()
        if (e.shiftKey) this.command('note')
        else this.startEdit('edit', this.sheet.dataState[`${this.sel.ar}:${this.sel.ac}`] ?? '')
        break
      case 'F3':
        e.preventDefault()
        if (e.shiftKey) this.$emit('formula:openPanel')
        else this.command('nameManager')
        break
      case 'Delete':
        e.preventDefault()
        this.command('clear', 'contents')
        break
      case 'Backspace':
        e.preventDefault()
        this.startEdit('enter', '')
        break
      case 'Escape':
        if (this.cutRange) {
          this.cutRange = null
          this.paintSelection()
        }
        break
      case 'Home':
        e.preventDefault()
        this.setActive(this.sel.ar, 0)
        this.afterSelect()
        break
      case 'PageDown':
      case 'PageUp': {
        e.preventDefault()
        const rows = Math.max(1, Math.floor(this.$root.$el.clientHeight / this.zoom / this.geo.rows.def) - 2)
        this.move(k === 'PageDown' ? rows : -rows, 0, e.shiftKey)
        break
      }
      case ' ':
        if (e.shiftKey) {
          e.preventDefault()
          this.selectWhole('row')
        }
        break
      case '=':
        if (e.altKey) {
          e.preventDefault()
          this.command('autosum', 'SUM')
        }
        break
      default:
        break
    }
  }

  editKeydown(e) {
    if (assistKeydown(e)) return
    const k = e.key
    const ctrl = e.ctrlKey || e.metaKey
    if (k === 'Enter') {
      if (e.altKey) {
        e.preventDefault()
        const ta = this.ta
        const pos = ta.selectionStart
        ta.value = ta.value.slice(0, pos) + '\n' + ta.value.slice(ta.selectionEnd)
        ta.setSelectionRange(pos + 1, pos + 1)
        this.onInputTa()
        return
      }
      e.preventDefault()
      this.commit('down', e.shiftKey, ctrl)
      return
    }
    if (k === 'Tab') {
      e.preventDefault()
      this.commit('right', e.shiftKey)
      return
    }
    if (k === 'Escape') {
      e.preventDefault()
      this.cancelEdit()
      return
    }
    if (k === 'F2') {
      e.preventDefault()
      this.mode = this.mode === 'enter' ? 'edit' : 'enter'
      return
    }
    if (k === 'F4') {
      e.preventDefault()
      this.toggleAbsolute()
      return
    }
    const arrows = {ArrowUp: 'up', ArrowDown: 'down', ArrowLeft: 'left', ArrowRight: 'right'}
    if (arrows[k] && this.mode === 'enter' && !e.shiftKey) {
      e.preventDefault()
      this.commit(arrows[k])
    }
  }

  // ---------------- мышь ----------------

  onMousedown(event) {
    if (event.button !== 0) return
    const target = event.target
    closeContextMenu()
    const fbtn = target.closest('[data-filter-col]')
    if (fbtn) {
      event.preventDefault()
      if (this.mode !== 'ready') this.commit('none')
      this.openFilter(+fbtn.dataset.filterCol, fbtn)
      return
    }
    if (target.closest('.dv-arrow')) {
      event.preventDefault()
      const dv = findValidation(this.sheet, this.sel.ar, this.sel.ac)
      if (dv && dv.type === 'list') this.openList(dv)
      return
    }
    const head = target.closest('[data-chart-head]')
    if (head && !target.closest('.chart-card__close') && !target.closest('.chart-card__menu')) {
      this.startChartDrag(head.closest('.chart-card'), event)
      return
    }
    const badge = target.closest('[data-table-move]')
    if (badge) {
      this.startTableDrag(badge.dataset.tableMove, event)
      return
    }
    if (target === this.ta) {
      return // клик внутри редактора — родное поведение каретки
    }
    if (target.dataset.resize) {
      event.preventDefault()
      this.startResize(target.dataset.resize, +(target.dataset.col ?? target.dataset.row), event)
      return
    }
    if (target.closest('[data-action]')) return
    const colH = target.closest('[data-col-header]')
    const rowH = target.closest('[data-row-header]')
    if (colH || rowH) {
      event.preventDefault()
      if (this.mode !== 'ready') {
        if (this.canPoint()) return
        this.commit('none')
      }
      this.startHeaderDrag(colH ? 'col' : 'row', +(colH ? colH.dataset.col : rowH.dataset.row), event)
      return
    }
    const cell = target.closest('.cell')
    if (!cell) return
    event.preventDefault()
    const [r, c] = parseId(cell.dataset.id)
    if (this.mode !== 'ready') {
      if (this.canPoint()) {
        this.startPointDrag(r, c, event)
        return
      }
      this.commit('none')
    }
    // маркер заполнения — правый нижний угол выделения
    if (cell.classList.contains('sel-corner')) {
      const b = cell.getBoundingClientRect()
      if (event.clientX > b.right - 8 && event.clientY > b.bottom - 8) {
        this.startFillDrag(event)
        return
      }
    }
    if (event.shiftKey) {
      this.extendTo(r, c)
      this.afterSelect(false)
    } else {
      this.setActive(r, c)
      this.afterSelect(false)
    }
    this.focus()
    this.startDragSelect(event)
  }

  startDragSelect(e) {
    let last = e
    const update = ev => {
      const hit = this.cellAtClamped(ev)
      if (!hit) return
      if (hit[0] !== this.sel.er || hit[1] !== this.sel.ec) {
        this.extendTo(hit[0], hit[1])
        this.paintSelection()
        this.emitSelection()
      }
    }
    const onMove = ev => {
      last = ev
      update(ev)
    }
    const stop = this.startAutoScroll(() => last, update)
    const onUp = () => {
      stop()
      document.removeEventListener('mousemove', onMove)
      document.removeEventListener('mouseup', onUp)
      if (this.painter) this.applyPainter()
      this.focus()
    }
    document.addEventListener('mousemove', onMove)
    document.addEventListener('mouseup', onUp)
  }

  selectWhole(axis) {
    const s = this.sheet
    const g = this.range
    if (axis === 'col') this.sel = {ar: 0, ac: g.c1, er: s.rowsCount - 1, ec: g.c2}
    else this.sel = {ar: g.r1, ac: 0, er: g.r2, ec: s.colsCount - 1}
    this.afterSelect(false)
  }

  startHeaderDrag(axis, index, e) {
    const s = this.sheet
    const apply = (from, to) => {
      if (axis === 'col') this.sel = {ar: 0, ac: from, er: s.rowsCount - 1, ec: to}
      else this.sel = {ar: from, ac: 0, er: to, ec: s.colsCount - 1}
      this.paintSelection()
      this.emitSelection()
    }
    const anchor = e.shiftKey ? (axis === 'col' ? this.sel.ac : this.sel.ar) : index
    apply(anchor, index)
    this.positionEditor()
    this.focus()
    let last = e
    const update = ev => {
      const hit = this.cellAtClamped(ev)
      if (hit) apply(anchor, axis === 'col' ? hit[1] : hit[0])
    }
    const onMove = ev => {
      last = ev
      const el = document.elementFromPoint(ev.clientX, ev.clientY)
      const h = el && el.closest && el.closest(axis === 'col' ? '[data-col-header]' : '[data-row-header]')
      if (h) apply(anchor, +(axis === 'col' ? h.dataset.col : h.dataset.row))
      else update(ev)
    }
    const stop = this.startAutoScroll(() => last, update)
    const onUp = () => {
      stop()
      document.removeEventListener('mousemove', onMove)
      document.removeEventListener('mouseup', onUp)
    }
    document.addEventListener('mousemove', onMove)
    document.addEventListener('mouseup', onUp)
  }

  startResize(type, index, e) {
    const z = this.zoom
    const axis = type === 'col' ? this.geo.cols : this.geo.rows
    const start = type === 'col' ? e.clientX : e.clientY
    const base = axis.size(index)
    const origin = (type === 'col' ? ROW_HEAD_WIDTH + this.geo.cols.offset(index) : HEADER_HEIGHT + this.geo.rows.offset(index))
    const guide = this.guide
    guide.className = 'resize-guide ' + type
    const el = this.$root.$el
    let size = base
    const place = () => {
      if (type === 'col') {
        guide.style.left = (origin + size) + 'px'
        guide.style.top = el.scrollTop / z + 'px'
        guide.style.height = el.clientHeight / z + 'px'
        guide.style.width = ''
      } else {
        guide.style.top = (origin + size) + 'px'
        guide.style.left = el.scrollLeft / z + 'px'
        guide.style.width = el.clientWidth / z + 'px'
        guide.style.height = ''
      }
    }
    place()
    guide.style.display = 'block'
    const onMove = ev => {
      const pos = type === 'col' ? ev.clientX : ev.clientY
      size = Math.max(type === 'col' ? 8 : 10, Math.round(base + (pos - start) / z))
      place()
    }
    const onUp = () => {
      document.removeEventListener('mousemove', onMove)
      document.removeEventListener('mouseup', onUp)
      guide.style.display = 'none'
      if (size === base) return
      // если изменяемая линия входит в выделенные целиком — меняем все сразу (как Excel)
      const g = this.range
      const full = type === 'col'
        ? g.r1 === 0 && g.r2 >= this.sheet.rowsCount - 1 && index >= g.c1 && index <= g.c2
        : g.c1 === 0 && g.c2 >= this.sheet.colsCount - 1 && index >= g.r1 && index <= g.r2
      const from = full ? (type === 'col' ? g.c1 : g.r1) : index
      const to = full ? (type === 'col' ? g.c2 : g.r2) : index
      for (let i = from; i <= to; i++) {
        this.$dispatch(actions.tableResize({type, id: String(i), value: size}))
      }
    }
    document.addEventListener('mousemove', onMove)
    document.addEventListener('mouseup', onUp)
  }

  /** Двойной клик по границе столбца — автоподбор ширины по содержимому. */
  autofitColumn(col) {
    const canvas = this._canvas || (this._canvas = document.createElement('canvas'))
    const ctx = canvas.getContext('2d')
    const sheet = this.sheet
    let max = 0
    for (const id of Object.keys(sheet.dataState)) {
      const [r, c] = parseId(id)
      if (c !== col || this.merges.get(id)) continue
      const st = sheet.stylesState[id] || {}
      const size = st.fontSize ? (/pt$/.test(st.fontSize) ? parseFloat(st.fontSize) * 4 / 3 : parseFloat(st.fontSize)) : 13
      ctx.font = `${st.fontStyle === 'italic' ? 'italic ' : ''}${st.fontWeight === 'bold' ? 'bold ' : ''}${size}px ${st.fontFamily || 'Calibri, Carlito, Roboto, sans-serif'}`
      const text = this.display.cell(this.sheetIndex, r, c).text
      const line = text.split('\n').reduce((a, b) => (b.length > a.length ? b : a), '')
      max = Math.max(max, ctx.measureText(line).width)
    }
    const width = Math.max(30, Math.min(800, Math.ceil(max + 14)))
    this.$dispatch(actions.tableResize({type: 'col', id: String(col), value: width}))
  }

  startFillDrag(e) {
    e.preventDefault()
    const src = this.range
    let target = src
    const preview = this.fillPreview
    const show = g => {
      const x = ROW_HEAD_WIDTH + this.geo.cols.offset(g.c1)
      const y = HEADER_HEIGHT + this.geo.rows.offset(g.r1)
      preview.style.cssText = `display:block;left:${x}px;top:${y}px;` +
        `width:${this.geo.cols.span(g.c1, g.c2)}px;height:${this.geo.rows.span(g.r1, g.r2)}px`
    }
    let last = e
    const update = ev => {
      const hit = this.cellAtClamped(ev)
      if (!hit) return
      const [r, c] = hit
      const down = r - src.r2
      const up = src.r1 - r
      const right = c - src.c2
      const left = src.c1 - c
      const v = Math.max(down, up)
      const h = Math.max(right, left)
      if (v <= 0 && h <= 0) target = src
      else if (v >= h) target = down > 0 ? {...src, r2: r} : {...src, r1: r}
      else target = right > 0 ? {...src, c2: c} : {...src, c1: c}
      show(target)
    }
    const onMove = ev => {
      last = ev
      update(ev)
    }
    show(src)
    const stop = this.startAutoScroll(() => last, update)
    const onUp = () => {
      stop()
      document.removeEventListener('mousemove', onMove)
      document.removeEventListener('mouseup', onUp)
      preview.style.display = 'none'
      if (target !== src && (target.r1 !== src.r1 || target.r2 !== src.r2 || target.c1 !== src.c1 || target.c2 !== src.c2)) {
        this.$dispatch(actions.autofill({source: src, target}))
        this.sel = {ar: target.r1, ac: target.c1, er: target.r2, ec: target.c2}
        this.afterSelect(false)
      }
      this.focus()
    }
    document.addEventListener('mousemove', onMove)
    document.addEventListener('mouseup', onUp)
  }

  onDblclick(event) {
    const target = event.target
    if (target.dataset.resize === 'col') {
      this.autofitColumn(+target.dataset.col)
      return
    }
    if (target.dataset.resize === 'row') {
      this.$dispatch(actions.tableResize({type: 'row', id: target.dataset.row, value: this.geo.rows.def}))
      return
    }
    const colH = target.closest('.col-title')
    const rowH = target.closest('.row-title')
    if (colH || rowH) {
      this.renameHeader(colH ? 'col' : 'row', +(colH ? colH.dataset.col : rowH.dataset.row))
      return
    }
    const cell = target.closest('.cell')
    if (cell && this.mode === 'ready') {
      const [r, c] = parseId(cell.dataset.id)
      this.setActive(r, c)
      this.afterSelect(false)
      this.startEdit('edit', this.sheet.dataState[`${this.sel.ar}:${this.sel.ac}`] ?? '')
    }
  }

  async renameHeader(axis, index) {
    const sheet = this.sheet
    const current = (axis === 'col' ? sheet.colTitles : sheet.rowTitles)[index] || ''
    const title = await promptDialog(
        t(axis === 'col' ? 'dialog.renameCol' : 'dialog.renameRow', {name: axis === 'col' ? colToLetters(index) : index + 1}),
        current, {hint: t('dialog.renameHint')})
    if (title !== null) {
      const make = axis === 'col' ? actions.setColTitle : actions.setRowTitle
      this.$dispatch(make({index, title}))
    }
    this.focus()
  }

  onClick(event) {
    const action = event.target.closest('[data-action]')?.dataset.action
    if (action === 'add-row' || action === 'add-col') {
      this.$dispatch(actions.tableGrow({axis: action === 'add-row' ? 'row' : 'col', count: action === 'add-row' ? 20 : 5}))
    } else if (action === 'remove-chart') {
      this.$dispatch(actions.removeChart(event.target.dataset.chart))
    } else if (action === 'chart-menu') {
      const el = event.target.closest('[data-action]')
      const r = el.getBoundingClientRect()
      this.chartMenu(el.dataset.chart, r.left, r.bottom + 2)
    } else if (action === 'select-all') {
      const s = this.sheet
      this.sel = {ar: 0, ac: 0, er: s.rowsCount - 1, ec: s.colsCount - 1}
      this.afterSelect(false)
      this.focus()
    }
  }

  startChartDrag(card, event) {
    event.preventDefault()
    const id = card.dataset.chart
    const startLeft = parseFloat(card.style.left) || 0
    const startTop = parseFloat(card.style.top) || 0
    const sx = event.pageX
    const sy = event.pageY
    const z = this.zoom
    card.classList.add('dragging')
    const onMove = e => {
      card.style.left = Math.max(0, startLeft + (e.pageX - sx) / z) + 'px'
      card.style.top = Math.max(0, startTop + (e.pageY - sy) / z) + 'px'
    }
    const onUp = () => {
      document.removeEventListener('mousemove', onMove)
      document.removeEventListener('mouseup', onUp)
      card.classList.remove('dragging')
      this.$dispatch(actions.moveChart({
        id, x: Math.max(0, parseFloat(card.style.left) || 0), y: Math.max(0, parseFloat(card.style.top) || 0)
      }))
    }
    document.addEventListener('mousemove', onMove)
    document.addEventListener('mouseup', onUp)
  }

  startTableDrag(id, event) {
    event.preventDefault()
    const tb = this.sheet.tables.find(x => x.id === id)
    if (!tb) return
    let lastCell = null
    const onMove = e => {
      const el = document.elementFromPoint(e.clientX, e.clientY)
      const cell = el && el.closest && el.closest('.cell')
      if (lastCell && lastCell !== cell) lastCell.classList.remove('drop-target')
      if (cell) {
        cell.classList.add('drop-target')
        lastCell = cell
      }
    }
    const onUp = e => {
      document.removeEventListener('mousemove', onMove)
      document.removeEventListener('mouseup', onUp)
      if (lastCell) lastCell.classList.remove('drop-target')
      const hit = this.cellAt(e.clientX, e.clientY)
      if (hit) {
        const dRow = hit[0] - tb.range.r1
        const dCol = hit[1] - tb.range.c1
        if (dRow || dCol) this.$dispatch(actions.moveTable({id, dRow, dCol}))
      }
    }
    document.addEventListener('mousemove', onMove)
    document.addEventListener('mouseup', onUp)
  }

  // ---------------- контекстное меню ----------------

  /** Меню графика: тип, серии на вспомогательной оси, название, удаление. */
  chartMenu(id, x, y) {
    const chart = (this.sheet.charts || []).find(c => c.id === id)
    if (!chart) return
    const read = (r, c) => this.display.cell(this.sheetIndex, r, c)
    const data = chartDataFromRange(this.sheet, chart.range, read)
    const series = data.series || []
    const sec = new Set(chart.secondary || [])
    const items = [
      {header: t('chart.type')},
      ...Object.entries(CHART_KEYS).map(([type, key]) => ({
        label: escapeHtml(t(key)), checked: chart.type === type,
        onClick: () => this.$dispatch(actions.updateChart(id, {type}))
      }))
    ]
    if (series.length > 1 && ['bar', 'hbar', 'area'].includes(chart.type)) {
      items.push({divider: true}, {header: t('chart.stack')})
      for (const mode of ['', 'stacked', 'percent']) {
        items.push({
          label: escapeHtml(t('chart.stack.' + (mode || 'none'))), checked: (chart.stack || '') === mode,
          onClick: () => this.$dispatch(actions.updateChart(id, {stack: mode || undefined}))
        })
      }
    }
    if (series.length > 1 && ['bar', 'line', 'area'].includes(chart.type)) {
      items.push({divider: true}, {header: t('chart.secondaryAxis')})
      series.forEach((s, i) => items.push({
        label: escapeHtml(s.name), checked: sec.has(i),
        onClick: () => {
          const next = new Set(sec)
          if (next.has(i)) next.delete(i)
          else next.add(i)
          this.$dispatch(actions.updateChart(id, {secondary: [...next].sort((a, b) => a - b)}))
        }
      }))
    }
    items.push({divider: true},
        {label: escapeHtml(t('chart.rename')) + '…', icon: 'title', onClick: async () => {
          const title = await promptDialog(t('chart.rename'), chart.title || '')
          if (title !== null) this.$dispatch(actions.updateChart(id, {title: title.trim()}))
          this.focus()
        }},
        {label: escapeHtml(t('chart.remove')), icon: 'delete', danger: true, onClick: () => this.$dispatch(actions.removeChart(id))})
    showContextMenu(x, y, items)
  }

  onContextmenu(event) {
    const target = event.target
    const card = target.closest('.chart-card')
    if (card) {
      event.preventDefault()
      this.chartMenu(card.dataset.chart, event.clientX, event.clientY)
      return
    }
    const colH = target.closest('[data-col-header]')
    const rowH = target.closest('[data-row-header]')
    const cell = target.closest('.cell')
    if (!colH && !rowH && !cell) return
    event.preventDefault()
    if (this.mode !== 'ready') this.commit('none')
    const g = this.range
    if (cell) {
      const [r, c] = parseId(cell.dataset.id)
      if (r < g.r1 || r > g.r2 || c < g.c1 || c > g.c2) {
        this.setActive(r, c)
        this.afterSelect(false)
      }
    } else if (colH) {
      const c = +colH.dataset.col
      if (c < g.c1 || c > g.c2 || g.r1 !== 0) this.startHeaderDragOnce('col', c)
    } else if (rowH) {
      const r = +rowH.dataset.row
      if (r < g.r1 || r > g.r2 || g.c1 !== 0) this.startHeaderDragOnce('row', r)
    }
    const sel = this.range
    const rows = sel.r2 - sel.r1 + 1
    const cols = sel.c2 - sel.c1 + 1
    const items = [
      {label: t('menu.cut'), icon: 'content_cut', hint: 'Ctrl+X', onClick: () => this.command('cut')},
      {label: t('menu.copy'), icon: 'content_copy', hint: 'Ctrl+C', onClick: () => this.command('copy')},
      {label: t('menu.paste'), icon: 'content_paste', hint: 'Ctrl+V', onClick: () => this.command('paste')},
      {divider: true}
    ]
    if (!cell || colH) {
      items.push(
          {label: t('menu.insertColsLeft', {n: cols}), icon: 'view_week', onClick: () => this.command('insertCols', 'left')},
          {label: t('menu.insertColsRight', {n: cols}), onClick: () => this.command('insertCols', 'right')},
          {label: t('menu.deleteCols', {n: cols}), danger: true, onClick: () => this.command('deleteCols')})
    }
    if (!cell || rowH) {
      items.push(
          {label: t('menu.insertRowsAbove', {n: rows}), icon: 'table_rows', onClick: () => this.command('insertRows', 'above')},
          {label: t('menu.insertRowsBelow', {n: rows}), onClick: () => this.command('insertRows', 'below')},
          {label: t('menu.deleteRows', {n: rows}), danger: true, onClick: () => this.command('deleteRows')})
    }
    if (cell) {
      items.push(
          {label: t('menu.insertRowsAbove', {n: rows}), icon: 'table_rows', onClick: () => this.command('insertRows', 'above')},
          {label: t('menu.insertColsLeft', {n: cols}), icon: 'view_week', onClick: () => this.command('insertCols', 'left')},
          {label: t('menu.deleteRows', {n: rows}), danger: true, onClick: () => this.command('deleteRows')},
          {label: t('menu.deleteCols', {n: cols}), danger: true, onClick: () => this.command('deleteCols')},
          {divider: true},
          {label: t('menu.clearContents'), icon: 'backspace', hint: 'Del', onClick: () => this.command('clear', 'contents')},
          {label: t('menu.clearFormats'), icon: 'format_clear', onClick: () => this.command('clear', 'formats')},
          {divider: true},
          {label: t('menu.sortAsc'), icon: 'arrow_upward', onClick: () => this.command('sort', true)},
          {label: t('menu.sortDesc'), icon: 'arrow_downward', onClick: () => this.command('sort', false)},
          {divider: true})
      const [r, c] = parseId(cell.dataset.id)
      const merged = findMerge(this.sheet, r, c)
      if (merged) {
        items.push({label: t('menu.unmerge'), icon: 'call_split', onClick: () => this.command('merge')})
      } else if (rows > 1 || cols > 1) {
        items.push({label: t('menu.merge'), icon: 'call_merge', onClick: () => this.command('merge')})
      }
      const note = (this.sheet.comments || {})[`${this.sel.ar}:${this.sel.ac}`]
      const pv = this.pivotAt(this.sel.ar, this.sel.ac)
      if (pv) {
        items.push(
            {label: t('pivot.refresh'), icon: 'refresh', onClick: () => this.refreshPivots(pv)},
            {label: t('pivot.edit') + '…', icon: 'tune', onClick: () => this.editPivot(pv)},
            {label: t('pivot.remove'), icon: 'delete', danger: true, onClick: () => {
              this.$dispatch(actions.removePivot(this.sheetIndex, pv.id))
              this.focus()
            }},
            {divider: true})
      }
      if (this.sparkGroupAt(this.sel.ar, this.sel.ac)) {
        items.push({label: t('spark.clear'), icon: 'timeline', onClick: () => this.command('clearSparklines')})
      }
      items.push(
          {label: t(note ? 'menu.editNote' : 'menu.addNote'), icon: 'sticky_note_2', hint: 'Shift+F2', onClick: () => this.command('note')},
          ...(note ? [{label: t('menu.deleteNote'), icon: 'speaker_notes_off', onClick: () => this.command('deleteNote')}] : []),
          {label: t('menu.defineName'), icon: 'label', onClick: () => this.command('defineName')},
          {divider: true})
      items.push({
        label: t('menu.freezeHere'),
        icon: 'ac_unit',
        onClick: () => this.command('freeze', 'panes')
      })
      if (this.sheet.freeze) {
        items.push({label: t('menu.unfreeze'), onClick: () => this.command('freeze', 'none')})
      }
      for (const tb of this.sheet.tables || []) {
        const g2 = tb.range
        if (r >= g2.r1 && r <= g2.r2 && c >= g2.c1 && c <= g2.c2) {
          items.push({divider: true}, {
            label: t('menu.removeTable', {name: escapeHtml(tb.name)}),
            danger: true,
            onClick: () => this.$dispatch(actions.removeTable(tb.id))
          })
        }
      }
    } else {
      items.push({divider: true},
          {label: t(colH ? 'menu.hideCols' : 'menu.hideRows'), icon: 'visibility_off', hint: colH ? 'Ctrl+0' : 'Ctrl+9', onClick: () => this.command(colH ? 'hideCols' : 'hideRows')},
          {label: t(colH ? 'menu.unhideCols' : 'menu.unhideRows'), icon: 'visibility', onClick: () => this.command(colH ? 'unhideCols' : 'unhideRows')},
          {divider: true}, {
        label: t(colH ? 'menu.autofitCol' : 'menu.resetRow'),
        onClick: () => (colH ? this.autofitColumn(+colH.dataset.col)
          : this.$dispatch(actions.tableResize({type: 'row', id: rowH.dataset.row, value: this.geo.rows.def})))
      }, {
        label: t(colH ? 'menu.renameCol' : 'menu.renameRow'),
        onClick: () => this.renameHeader(colH ? 'col' : 'row', +(colH ? colH.dataset.col : rowH.dataset.row))
      })
    }
    showContextMenu(event.clientX, event.clientY, items)
  }

  startHeaderDragOnce(axis, index) {
    const s = this.sheet
    if (axis === 'col') this.sel = {ar: 0, ac: index, er: s.rowsCount - 1, ec: index}
    else this.sel = {ar: index, ac: 0, er: index, ec: s.colsCount - 1}
    this.afterSelect(false)
  }

  // ---------------- буфер обмена ----------------

  ownsFocus() {
    const a = document.activeElement
    return a === this.ta && this.mode === 'ready'
  }

  buildClipboard() {
    const g = this.range
    const sheet = this.sheet
    const cells = []
    const tsv = []
    const html = []
    for (let r = g.r1; r <= g.r2; r++) {
      if (this.isHidden('row', r)) continue // как в Excel: скрытые фильтром не копируются
      const line = []
      const tline = []
      const hline = []
      for (let c = g.c1; c <= g.c2; c++) {
        if (this.isHidden('col', c)) continue
        const id = `${r}:${c}`
        const st = sheet.stylesState[id]
        line.push({value: sheet.dataState[id] || '', style: st})
        const text = this.display.cell(this.sheetIndex, r, c).text
        tline.push(/[\t\n"]/.test(text) ? `"${text.replace(/"/g, '""')}"` : text)
        const css = st ? cellCss({...st, border: undefined}, {align: st.textAlign || 'left'})
            .replace(/justify-content:[^;]+;|align-items:[^;]+;/g, '') : ''
        hline.push(`<td style="${escapeHtml(css)}">${escapeHtml(text).replace(/\n/g, '<br>')}</td>`)
      }
      cells.push(line)
      tsv.push(tline.join('\t'))
      html.push(`<tr>${hline.join('')}</tr>`)
    }
    const merges = (sheet.merges || [])
        .filter(m => m.r1 >= g.r1 && m.r2 <= g.r2 && m.c1 >= g.c1 && m.c2 <= g.c2)
        .map(m => ({r1: m.r1 - g.r1, c1: m.c1 - g.c1, r2: m.r2 - g.r1, c2: m.c2 - g.c1}))
    this.clipboard = {cells, merges, row: g.r1, col: g.c1, tsv: tsv.join('\n'), range: g, sheet: this.sheetIndex}
    return {text: this.clipboard.tsv, html: `<table>${html.join('')}</table>`}
  }

  onCopy(e) {
    if (!this.ownsFocus()) return
    const {text, html} = this.buildClipboard()
    this.cutRange = null
    if (e.clipboardData) {
      e.clipboardData.setData('text/plain', text)
      e.clipboardData.setData('text/html', html)
      e.preventDefault()
    }
    this.paintSelection()
  }

  onCut(e) {
    if (!this.ownsFocus()) return
    const {text, html} = this.buildClipboard()
    this.cutRange = this.range
    if (e.clipboardData) {
      e.clipboardData.setData('text/plain', text)
      e.clipboardData.setData('text/html', html)
      e.preventDefault()
    }
    this.paintSelection()
  }

  onPaste(e) {
    if (!this.ownsFocus()) return
    e.preventDefault()
    const text = e.clipboardData ? e.clipboardData.getData('text/plain') : ''
    this.pasteText(text)
  }

  pasteText(text) {
    const {ar: row, ac: col} = this.sel
    const clip = this.clipboard
    const norm = s => String(s || '').replace(/\r/g, '').replace(/\n$/, '')
    if (clip && (text === undefined || norm(text) === norm(clip.tsv))) {
      if (this.cutRange && clip.sheet === this.sheetIndex) {
        const g = this.cutRange
        this.$dispatch(actions.moveRange({range: g, dRow: row - g.r1, dCol: col - g.c1}))
        this.cutRange = null
        this.clipboard = null
      } else {
        const dRow = row - clip.row
        const dCol = col - clip.col
        const cells = clip.cells.map(line => line.map(c => ({...c, value: translateFormula(c.value, dRow, dCol)})))
        this.$dispatch(actions.pasteRange({row, col, cells, merges: clip.merges}))
      }
      const h = clip.cells.length
      const w = clip.cells[0]?.length || 1
      this.sel = {ar: row, ac: col, er: row + h - 1, ec: col + w - 1}
      this.afterSelect(false)
      return
    }
    if (!text) return
    const rows = parseTsv(text)
    const cells = rows.map(line => line.map(v => ({value: v.startsWith('=') ? v : v})))
    this.$dispatch(actions.pasteRange({row, col, cells, merges: []}))
    this.sel = {ar: row, ac: col, er: row + rows.length - 1, ec: col + Math.max(...rows.map(l => l.length)) - 1}
    this.afterSelect(false)
  }

  // ---------------- команды (лента, меню, горячие клавиши) ----------------

  rangeIds(g = this.range) {
    const ids = []
    const area = (g.r2 - g.r1 + 1) * (g.c2 - g.c1 + 1)
    if (area > MAX_STYLE_CELLS) {
      // огромное выделение (весь лист) — стилизуем только используемую область
      const [lr, lc] = this.lastUsedCell()
      g = {r1: g.r1, c1: g.c1, r2: Math.min(g.r2, lr), c2: Math.min(g.c2, lc)}
    }
    for (let r = g.r1; r <= g.r2; r++) for (let c = g.c1; c <= g.c2; c++) ids.push(`${r}:${c}`)
    return ids
  }

  activeStyle() {
    return this.sheet.stylesState[`${this.sel.ar}:${this.sel.ac}`] || {}
  }

  patch(patch) {
    if (this.mode !== 'ready') this.commit('none')
    this.$dispatch(actions.patchStyles({ids: this.rangeIds(), patch}))
    this.focus()
  }

  toggleStyle(prop, value) {
    const on = this.activeStyle()[prop] === value
    this.patch({[prop]: on ? undefined : value})
  }

  toggleDecoration(part) {
    const cur = (this.activeStyle().textDecoration || '').split(' ').filter(p => p && p !== 'none')
    const has = cur.includes(part)
    const next = has ? cur.filter(p => p !== part) : [...cur, part]
    next.sort((a, b) => (a === 'underline' ? -1 : b === 'underline' ? 1 : 0))
    this.patch({textDecoration: next.length ? next.join(' ') : undefined})
  }

  fillDirection(dir) {
    const g = this.range
    if (dir === 'down') {
      if (g.r1 === g.r2) {
        if (g.r1 === 0) return
        this.$dispatch(actions.autofill({source: {...g, r1: g.r1 - 1, r2: g.r1 - 1}, target: {...g, r1: g.r1 - 1}}))
      } else {
        // Ctrl+D копирует первую строку выделения (без продолжения ряда)
        const cells = {}
        const styles = {}
        for (let r = g.r1 + 1; r <= g.r2; r++) {
          for (let c = g.c1; c <= g.c2; c++) {
            const raw = this.sheet.dataState[`${g.r1}:${c}`] ?? ''
            cells[`${r}:${c}`] = raw === '' ? null : translateFormula(raw, r - g.r1, 0)
            styles[`${r}:${c}`] = this.sheet.stylesState[`${g.r1}:${c}`] ?? null
          }
        }
        this.$dispatch(actions.setCells({cells, styles}))
      }
    } else {
      if (g.c1 === g.c2) {
        if (g.c1 === 0) return
        this.$dispatch(actions.autofill({source: {...g, c1: g.c1 - 1, c2: g.c1 - 1}, target: {...g, c1: g.c1 - 1}}))
      } else {
        const cells = {}
        const styles = {}
        for (let r = g.r1; r <= g.r2; r++) {
          for (let c = g.c1 + 1; c <= g.c2; c++) {
            const raw = this.sheet.dataState[`${r}:${g.c1}`] ?? ''
            cells[`${r}:${c}`] = raw === '' ? null : translateFormula(raw, 0, c - g.c1)
            styles[`${r}:${c}`] = this.sheet.stylesState[`${r}:${g.c1}`] ?? null
          }
        }
        this.$dispatch(actions.setCells({cells, styles}))
      }
    }
  }

  insertNow(time) {
    const d = new Date()
    const p = n => String(n).padStart(2, '0')
    const text = time
      ? `${p(d.getHours())}:${p(d.getMinutes())}`
      : `${p(d.getDate())}.${p(d.getMonth() + 1)}.${d.getFullYear()}`
    this.startEdit('enter', text)
  }

  openFind(replace) {
    openFindDialog({
      replace,
      sheet: () => this.sheet,
      display: () => this.display,
      sheetIndex: () => this.sheetIndex,
      start: () => [this.sel.ar, this.sel.ac],
      select: (r, c) => {
        this.setActive(r, c)
        this.afterSelect()
      },
      apply: cells => this.$dispatch(actions.setCells({cells})),
      done: () => this.focus()
    })
  }

  autosum(fn) {
    const s = this.sheet
    const g = this.range
    const isNum = (r, c) => {
      const raw = s.dataState[`${r}:${c}`]
      if (!raw) return false
      return typeof this.display.cell(this.sheetIndex, r, c).value === 'number'
    }
    if (g.r1 === g.r2 && g.c1 === g.c2) {
      const {ar: r, ac: c} = this.sel
      let top = r - 1
      while (top >= 0 && isNum(top, c)) top--
      let formula
      if (top < r - 1) {
        formula = `=${fn}(${refText(top + 1, c)}:${refText(r - 1, c)})`
      } else {
        let left = c - 1
        while (left >= 0 && isNum(r, left)) left--
        formula = left < c - 1 ? `=${fn}(${refText(r, left + 1)}:${refText(r, c - 1)})` : `=${fn}()`
      }
      this.startEdit('edit', formula)
      if (formula.endsWith('()')) this.ta.setSelectionRange(formula.length - 1, formula.length - 1)
      return
    }
    // выделен диапазон: итоги под каждым столбцом
    const cells = {}
    const below = g.r2 + 1
    for (let c = g.c1; c <= g.c2; c++) {
      cells[`${below}:${c}`] = `=${fn}(${refText(g.r1, c)}:${refText(g.r2, c)})`
    }
    this.$dispatch(actions.setCells({cells}))
  }

  async insertTable() {
    let g = this.range
    if (g.r1 === g.r2 && g.c1 === g.c2) g = currentRegion(this.sheet, g.r1, g.c1)
    const count = (this.sheet.tables || []).length + 1
    const name = await promptDialog(t('dialog.tableName'), `${t('table.defaultName')} ${count}`)
    if (name !== null) {
      this.$dispatch(actions.addTable({name: name.trim() || `${t('table.defaultName')} ${count}`, range: g}))
    }
    this.focus()
  }

  insertChart(arg) {
    // «тип:накопление» — например bar:stacked
    const [type, stack] = String(arg).split(':')
    let g = this.range
    if (g.r1 === g.r2 && g.c1 === g.c2) g = currentRegion(this.sheet, g.r1, g.c1)
    const el = this.$root.$el
    // карточка появляется в видимой части листа
    const x = el.scrollLeft / this.zoom + 80
    const y = el.scrollTop / this.zoom + 60
    this.$dispatch(actions.addChart({type, title: '', range: g, ...(stack ? {stack} : {})}))
    const charts = this.sheet.charts
    const last = charts[charts.length - 1]
    if (last) this.$dispatch(actions.moveChart({id: last.id, x, y}))
  }

  async customFormat() {
    const cur = this.activeStyle().numFmt || 'General'
    const fmt = await promptDialog(t('dialog.customFormat'), cur, {hint: t('dialog.customFormatHint')})
    if (fmt !== null) this.patch({numFmt: fmt.trim() && fmt.trim() !== 'General' ? fmt.trim() : undefined})
    this.focus()
  }

  command(name, arg) {
    if (name === 'focus') {
      this.focus()
      return
    }
    if (name === 'nowDate') {
      this.insertNow(false)
      return
    }
    if (this.mode !== 'ready' && !['zoom'].includes(name)) this.commit('none')
    const g = this.range
    switch (name) {
      case 'style':
        this.patch(arg)
        break
      case 'toggle':
        this.toggleStyle(arg.prop, arg.value)
        break
      case 'decoration':
        this.toggleDecoration(arg)
        break
      case 'fontSize': {
        const cur = parseFloat(this.activeStyle().fontSize) || 11
        const sizes = [6, 8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72]
        const next = arg > 0 ? sizes.find(s => s > cur) || cur : [...sizes].reverse().find(s => s < cur) || cur
        this.patch({fontSize: next + 'pt'})
        break
      }
      case 'border':
        this.$dispatch(actions.setBorders({range: g, mode: arg.mode, color: arg.color}))
        break
      case 'numFmt':
        this.patch({numFmt: arg && arg !== 'General' ? arg : undefined})
        break
      case 'customFormat':
        this.customFormat()
        return
      case 'decimals': {
        const st = this.activeStyle()
        const v = this.display.cell(this.sheetIndex, this.sel.ar, this.sel.ac).value
        this.patch({numFmt: changeDecimals(st.numFmt, arg, typeof v === 'number' ? v : 0)})
        break
      }
      case 'merge': {
        const existing = findMerge(this.sheet, g.r1, g.c1)
        const same = existing && existing.r1 === g.r1 && existing.c1 === g.c1 && existing.r2 === g.r2 && existing.c2 === g.c2
        if (same || (g.r1 === g.r2 && g.c1 === g.c2 && existing)) {
          this.$dispatch(actions.unmergeCells(existing))
        } else if (g.r1 !== g.r2 || g.c1 !== g.c2) {
          this.$dispatch(actions.mergeCells(g))
          if (arg === 'center') {
            this.$dispatch(actions.patchStyles({ids: [`${g.r1}:${g.c1}`], patch: {textAlign: 'center', verticalAlign: 'middle'}}))
          }
          this.sel = {ar: g.r1, ac: g.c1, er: g.r2, ec: g.c2}
        }
        break
      }
      case 'wrap':
        this.patch({wrap: this.activeStyle().wrap ? undefined : true})
        break
      case 'clear':
        this.$dispatch(actions.clearRange({range: g, what: arg}))
        break
      case 'sort': {
        let rg = g
        if (g.r1 === g.r2 && g.c1 === g.c2) rg = currentRegion(this.sheet, g.r1, g.c1)
        const af = this.sheet.autoFilter
        const inFilter = af && rg.r1 >= af.range.r1 && rg.r2 <= af.range.r2
        if (inFilter) rg = af.range
        const header = inFilter || guessHeader(this.sheet, rg)
        const start = header ? rg.r1 + 1 : rg.r1
        const order = displayOrder(this.display, this.sheetIndex, start, rg.r2, this.sel.ac, !!arg)
        this.$dispatch(actions.sortRange({range: rg, col: this.sel.ac, asc: !!arg, header, order}))
        if (inFilter) this.reapplyFilter()
        break
      }
      case 'autosum':
        this.autosum(arg || 'SUM')
        return
      case 'freeze': {
        const kinds = {
          none: [0, 0],
          row: [1, 0],
          col: [0, 1],
          panes: [this.sel.ar, this.sel.ac]
        }
        const [rows, cols] = kinds[arg] || [0, 0]
        this.$dispatch(actions.setFreeze(rows, cols))
        break
      }
      case 'grid':
        this.$dispatch(actions.toggleGrid())
        break
      case 'zoom':
        this.setZoom(arg)
        return
      case 'insertTable':
        this.insertTable()
        return
      case 'chart':
        this.insertChart(arg)
        break
      case 'find':
        this.openFind(!!arg)
        return
      case 'copy':
        this.focus()
        document.execCommand('copy')
        break
      case 'cut':
        this.focus()
        document.execCommand('cut')
        break
      case 'paste':
        this.focus()
        if (navigator.clipboard && navigator.clipboard.readText) {
          navigator.clipboard.readText().then(text => this.pasteText(text)).catch(() => this.pasteText(undefined))
        } else {
          this.pasteText(undefined)
        }
        break
      case 'insertRows': {
        const n = g.r2 - g.r1 + 1
        this.$dispatch(actions.tableInsert({axis: 'row', index: arg === 'below' ? g.r2 + 1 : g.r1, count: n}))
        break
      }
      case 'insertCols': {
        const n = g.c2 - g.c1 + 1
        this.$dispatch(actions.tableInsert({axis: 'col', index: arg === 'right' ? g.c2 + 1 : g.c1, count: n}))
        break
      }
      case 'deleteRows':
        this.$dispatch(actions.tableDelete({axis: 'row', index: g.r1, count: g.r2 - g.r1 + 1}))
        this.setActive(g.r1, this.sel.ac)
        break
      case 'deleteCols':
        this.$dispatch(actions.tableDelete({axis: 'col', index: g.c1, count: g.c2 - g.c1 + 1}))
        this.setActive(this.sel.ar, g.c1)
        break
      case 'painter':
        this.painter = {...this.activeStyle()}
        this.$root.$el.classList.add('painting')
        break
      case 'fill':
        this.fillDirection(arg)
        break
      case 'pivot':
        this.insertPivot()
        return
      case 'refreshPivots':
        this.refreshPivots()
        return
      case 'sparkline':
        this.insertSparklines(arg)
        return
      case 'clearSparklines':
        this.clearSparklines()
        return
      case 'note':
        this.editNote()
        return
      case 'deleteNote': {
        const ids = this.rangeIds().filter(id => (this.sheet.comments || {})[id])
        if (ids.length > 1) this.$dispatch(actions.clearRange({range: g, what: 'comments'}))
        else this.$dispatch(actions.setComment({id: `${this.sel.ar}:${this.sel.ac}`, text: null}))
        break
      }
      case 'filter':
        this.toggleFilter()
        break
      case 'clearFilter':
        if (this.sheet.autoFilter) this.applyFilterColumns({})
        break
      case 'reapplyFilter':
        this.reapplyFilter()
        break
      case 'validation':
        this.editValidation()
        return
      case 'cf':
        this.addCf(arg.kind, arg.arg)
        return
      case 'cfClear':
        this.$dispatch(actions.clearCondFormats(arg === 'sheet' ? null : g))
        break
      case 'cfManage':
        this.manageCf()
        return
      case 'defineName':
        this.defineName()
        return
      case 'nameManager':
        this.manageNames()
        return
      case 'hideRows':
      case 'unhideRows':
      case 'hideCols':
      case 'unhideCols': {
        const rows = name.endsWith('Rows')
        const hide = name.startsWith('hide')
        // «Показать» по выделению из одной линии раскрывает и соседние скрытые
        let from = rows ? g.r1 : g.c1
        let to = rows ? g.r2 : g.c2
        if (!hide && from === to) {
          const axis = rows ? 'row' : 'col'
          while (from > 0 && this.isHidden(axis, from - 1)) from--
          const max = rows ? this.sheet.rowsCount : this.sheet.colsCount
          while (to < max - 1 && this.isHidden(axis, to + 1)) to++
        }
        this.$dispatch(actions.hideLines({axis: rows ? 'row' : 'col', from, to, hidden: hide}))
        if (hide) {
          const [r, c] = this.stepVisible(rows ? g.r2 : this.sel.ar, rows ? this.sel.ac : g.c2, rows ? 1 : 0, rows ? 0 : 1)
          this.setActive(r, c)
        }
        break
      }
      default:
        break
    }
    this.clampSelection()
    this.afterSelect(false)
    this.focus()
  }

  applyPainter() {
    const st = this.painter
    this.painter = null
    this.$root.$el.classList.remove('painting')
    const styles = {}
    for (const id of this.rangeIds()) styles[id] = Object.keys(st).length ? {...st} : null
    this.$dispatch(actions.setCells({cells: {}, styles}))
  }
}

/** Разбор TSV из буфера (кавычки, переводы строк внутри ячеек — как отдаёт Excel). */
export function parseTsv(text) {
  const src = String(text).replace(/\r\n?/g, '\n').replace(/\n$/, '')
  const rows = [[]]
  let field = ''
  let quoted = false
  for (let i = 0; i < src.length; i++) {
    const ch = src[i]
    if (quoted) {
      if (ch === '"' && src[i + 1] === '"') {
        field += '"'
        i++
      } else if (ch === '"') {
        quoted = false
      } else {
        field += ch
      }
    } else if (ch === '"' && field === '') {
      quoted = true
    } else if (ch === '\t') {
      rows[rows.length - 1].push(field)
      field = ''
    } else if (ch === '\n') {
      rows[rows.length - 1].push(field)
      rows.push([])
      field = ''
    } else {
      field += ch
    }
  }
  rows[rows.length - 1].push(field)
  return rows
}
