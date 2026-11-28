// Лента в стиле Excel: вкладки «Главная», «Вставка», «Данные», «Вид».
// Кнопки шлют команды в таблицу через эмиттер ('cmd', name, arg).
// Состояние кнопок (жирный, выравнивание, шрифт, формат) обновляется по выделению
// на месте, без перерисовки ленты — чтобы не сбивать фокус у выпадающих списков.

import {ExcelComponent} from '@core/ExcelComponent'
import {escapeHtml} from '@core/utils'
import {formatKind, presetFormat} from '@core/format/numfmt'
import {showContextMenu} from '@/components/context-menu/contextMenu'
import {showColorPicker} from '@/components/toolbar/colorPicker'
import {t} from '@/i18n'
import {ICON_GROUPS, iconRow} from '@/components/dialog/featureDialogs'

const FONTS = ['Calibri', 'Arial', 'Times New Roman', 'Verdana', 'Tahoma', 'Georgia',
  'Courier New', 'Segoe UI', 'Roboto', 'Consolas', 'Trebuchet MS', 'Comic Sans MS']
const SIZES = [8, 9, 10, 11, 12, 14, 16, 18, 20, 24, 28, 36, 48, 72]
const FORMATS = ['general', 'number', 'currency', 'accounting', 'percent', 'date', 'longdate',
  'time', 'datetime', 'scientific', 'text']

function btn(cmd, icon, title, {arg, toggle, big, label, cls = ''} = {}) {
  const a = arg === undefined ? '' : ` data-arg='${escapeHtml(JSON.stringify(arg))}'`
  const tg = toggle ? ` data-toggle="${toggle}"` : ''
  const text = label ? `<span class="rb-label">${escapeHtml(label)}</span>` : ''
  return `<button class="rb-btn${big ? ' rb-big' : ''} ${cls}" data-cmd="${cmd}"${a}${tg} title="${escapeHtml(title)}">` +
    `<i class="material-icons">${icon}</i>${text}</button>`
}

function group(title, body) {
  return `<div class="rb-group"><div class="rb-group__body">${body}</div>` +
    `<div class="rb-group__title">${escapeHtml(title)}</div></div>`
}

function homeTab() {
  const font = `
    <div class="rb-row">
      <select class="rb-select rb-font" data-select="fontFamily" title="${escapeHtml(t('rb.font'))}">
        ${FONTS.map(f => `<option value="${f}" style="font-family:'${f}'">${f}</option>`).join('')}
      </select>
      <select class="rb-select rb-size" data-select="fontSize" title="${escapeHtml(t('rb.fontSize'))}">
        ${SIZES.map(s => `<option value="${s}">${s}</option>`).join('')}
      </select>
      ${btn('fontSize', 'text_increase', t('rb.growFont'), {arg: 1})}
      ${btn('fontSize', 'text_decrease', t('rb.shrinkFont'), {arg: -1})}
    </div>
    <div class="rb-row">
      ${btn('toggle', 'format_bold', t('rb.bold') + ' (Ctrl+B)', {arg: {prop: 'fontWeight', value: 'bold'}, toggle: 'bold'})}
      ${btn('toggle', 'format_italic', t('rb.italic') + ' (Ctrl+I)', {arg: {prop: 'fontStyle', value: 'italic'}, toggle: 'italic'})}
      ${btn('decoration', 'format_underlined', t('rb.underline') + ' (Ctrl+U)', {arg: 'underline', toggle: 'underline'})}
      ${btn('decoration', 'strikethrough_s', t('rb.strike') + ' (Ctrl+5)', {arg: 'line-through', toggle: 'strike'})}
      <span class="rb-sep"></span>
      ${btn('borderMenu', 'border_all', t('rb.borders'))}
      <button class="rb-btn rb-color" data-cmd="fillColor" title="${escapeHtml(t('rb.fill'))}">
        <i class="material-icons">format_color_fill</i><span class="rb-swatch" data-swatch="fill" style="background:#FFFF00"></span></button>
      <button class="rb-btn rb-color" data-cmd="fontColor" title="${escapeHtml(t('rb.fontColor'))}">
        <i class="material-icons">format_color_text</i><span class="rb-swatch" data-swatch="font" style="background:#FF0000"></span></button>
    </div>`
  const align = `
    <div class="rb-row">
      ${btn('style', 'vertical_align_top', t('rb.alignTop'), {arg: {verticalAlign: 'top'}, toggle: 'v-top'})}
      ${btn('style', 'vertical_align_center', t('rb.alignMiddle'), {arg: {verticalAlign: 'middle'}, toggle: 'v-middle'})}
      ${btn('style', 'vertical_align_bottom', t('rb.alignBottom'), {arg: {verticalAlign: undefined}, toggle: 'v-bottom'})}
      <span class="rb-sep"></span>
      ${btn('wrap', 'wrap_text', t('rb.wrap'), {toggle: 'wrap'})}
    </div>
    <div class="rb-row">
      ${btn('style', 'format_align_left', t('rb.alignLeft'), {arg: {textAlign: 'left'}, toggle: 'h-left'})}
      ${btn('style', 'format_align_center', t('rb.alignCenter'), {arg: {textAlign: 'center'}, toggle: 'h-center'})}
      ${btn('style', 'format_align_right', t('rb.alignRight'), {arg: {textAlign: 'right'}, toggle: 'h-right'})}
      <span class="rb-sep"></span>
      ${btn('merge', 'call_merge', t('rb.mergeCenter'), {arg: 'center', toggle: 'merged'})}
    </div>`
  const number = `
    <div class="rb-row">
      <select class="rb-select rb-numfmt" data-select="numFmt" title="${escapeHtml(t('rb.numberFormat'))}">
        ${FORMATS.map(k => `<option value="${k}">${escapeHtml(t('fmt.' + k))}</option>`).join('')}
        <option value="custom">${escapeHtml(t('fmt.custom'))}</option>
      </select>
    </div>
    <div class="rb-row">
      ${btn('numFmt', 'payments', t('rb.currency'), {arg: '@currency'})}
      ${btn('numFmt', 'percent', t('rb.percent'), {arg: '0%'})}
      <button class="rb-btn rb-text" data-cmd="numFmt" data-arg='"#,##0"' title="${escapeHtml(t('rb.thousands'))}">000</button>
      ${btn('decimals', 'add', t('rb.incDecimal'), {arg: 1, label: ',0'})}
      ${btn('decimals', 'remove', t('rb.decDecimal'), {arg: -1, label: ',0'})}
    </div>`
  const editing = `
    <div class="rb-row">
      ${btn('autosumMenu', 'functions', t('rb.autosum') + ' (Alt+=)', {label: t('rb.autosumShort')})}
      ${btn('clearMenu', 'format_clear', t('rb.clear'))}
    </div>
    <div class="rb-row">
      ${btn('sortMenu', 'sort', t('rb.sort'))}
      ${btn('find', 'search', t('rb.find') + ' (Ctrl+F)')}
      ${btn('fillMenu', 'south', t('rb.fill'))}
    </div>`
  const clipboard = `
    ${btn('paste', 'content_paste', t('menu.paste') + ' (Ctrl+V)', {big: true, label: t('menu.paste')})}
    <div class="rb-col">
      ${btn('cut', 'content_cut', t('menu.cut') + ' (Ctrl+X)')}
      ${btn('copy', 'content_copy', t('menu.copy') + ' (Ctrl+C)')}
      ${btn('painter', 'format_paint', t('rb.painter'))}
    </div>`
  const cells = `
    <div class="rb-col">
      ${btn('insertMenu', 'add_box', t('rb.insertCells'), {label: t('rb.insert')})}
      ${btn('deleteMenu', 'indeterminate_check_box', t('rb.deleteCells'), {label: t('rb.delete')})}
    </div>`
  const styles = `
    ${btn('cfMenu', 'format_color_fill', t('rb.condFormat'), {big: true, label: t('rb.condFormatShort'), cls: 'rb-cf'})}
    ${btn('insertTable', 'grid_on', t('rb.formatAsTable'), {big: true, label: t('rb.table')})}`
  return group(t('rb.clipboard'), clipboard) + group(t('rb.fontGroup'), font) +
    group(t('rb.alignment'), align) + group(t('rb.number'), number) +
    group(t('rb.styles'), styles) + group(t('rb.cells'), cells) + group(t('rb.editing'), editing)
}

function insertTab() {
  return group(t('rb.tables'), btn('insertTable', 'grid_on', t('rb.formatAsTable'), {big: true, label: t('rb.table')})) +
    group(t('rb.charts'),
        btn('chart', 'bar_chart', t('chart.bar'), {arg: 'bar', big: true, label: t('chart.barShort')}) +
        btn('chart', 'show_chart', t('chart.line'), {arg: 'line', big: true, label: t('chart.lineShort')}) +
        btn('chart', 'pie_chart', t('chart.pie'), {arg: 'pie', big: true, label: t('chart.pieShort')}) +
        btn('chartMore', 'insights', t('chart.more'), {big: true, label: t('chart.moreShort')})) +
    group(t('spark.group'),
        btn('sparkline', 'show_chart', t('spark.line'), {arg: 'line', big: true, label: t('spark.lineShort')}) +
        btn('sparkline', 'bar_chart', t('spark.column'), {arg: 'column', big: true, label: t('spark.columnShort')}) +
        btn('sparkline', 'stacked_bar_chart', t('spark.winloss'), {arg: 'winloss', big: true, label: t('spark.winlossShort')})) +
    group(t('pivot.group'), btn('pivot', 'pivot_table_chart', t('pivot.insert'), {big: true, label: t('pivot.short')})) +
    group(t('rb.functions'),
        btn('insertFunction', 'functions', t('formula.insertFunction'), {big: true, label: t('rb.function')}) +
        btn('now', 'today', t('rb.insertDate') + ' (Ctrl+;)', {big: true, label: t('rb.date')}))
}

function dataTab() {
  return group(t('pivot.group'), btn('refreshPivots', 'refresh', t('pivot.refreshAll'), {big: true, label: t('pivot.refreshShort')})) +
    group(t('rb.sortFilter'),
      btn('sort', 'arrow_upward', t('menu.sortAsc'), {arg: true, big: true, label: 'A→Z'}) +
      btn('sort', 'arrow_downward', t('menu.sortDesc'), {arg: false, big: true, label: 'Z→A'}) +
      btn('filter', 'filter_alt', t('rb.filter') + ' (Ctrl+Shift+L)', {big: true, label: t('rb.filterShort'), toggle: 'filter'}) +
      `<div class="rb-col">
        ${btn('clearFilter', 'filter_alt_off', t('rb.clearFilter'), {label: t('rb.clearFilterShort')})}
        ${btn('reapplyFilter', 'refresh', t('rb.reapplyFilter'), {label: t('rb.reapplyShort')})}
      </div>`) +
    group(t('rb.dataTools'),
        btn('validation', 'rule', t('rb.validation'), {big: true, label: t('rb.validationShort')}) +
        btn('find', 'manage_search', t('rb.replace') + ' (Ctrl+H)', {arg: true, big: true, label: t('rb.replaceShort')}) +
        btn('fill', 'south', t('rb.fillDown') + ' (Ctrl+D)', {arg: 'down', big: true, label: t('rb.fillDownShort')}) +
        btn('fill', 'east', t('rb.fillRight') + ' (Ctrl+R)', {arg: 'right', big: true, label: t('rb.fillRightShort')})) +
    group(t('rb.files'),
        btn('import', 'upload_file', t('header.open'), {big: true, label: t('rb.openShort')}) +
        btn('export', 'download', t('header.saveXlsx'), {arg: 'xlsx', big: true, label: '.xlsx'}) +
        btn('export', 'description', t('header.saveCsv'), {arg: 'csv', big: true, label: '.csv'}))
}

function formulasTab() {
  return group(t('rb.functionLib'),
      btn('insertFunction', 'functions', t('formula.insertFunction') + ' (Shift+F3)', {big: true, label: t('rb.function')}) +
      btn('autosumMenu', 'summarize', t('rb.autosum') + ' (Alt+=)', {big: true, label: t('rb.autosumShort')})) +
    group(t('rb.definedNames'),
        btn('defineName', 'label', t('rb.defineName'), {big: true, label: t('rb.defineNameShort')}) +
        btn('nameManager', 'list_alt', t('rb.nameManager') + ' (Ctrl+F3)', {big: true, label: t('rb.nameManagerShort')}))
}

function reviewTab() {
  return group(t('rb.notes'),
      btn('note', 'sticky_note_2', t('rb.newNote') + ' (Shift+F2)', {big: true, label: t('rb.newNoteShort')}) +
      btn('deleteNote', 'speaker_notes_off', t('rb.deleteNote'), {big: true, label: t('rb.deleteNoteShort')}))
}

function viewTab() {
  return group(t('rb.window'),
      btn('freezeMenu', 'ac_unit', t('rb.freeze'), {big: true, label: t('rb.freezeShort')})) +
    group(t('rb.show'),
        btn('grid', 'grid_4x4', t('rb.gridlines'), {big: true, label: t('rb.gridShort'), toggle: 'grid'})) +
    group(t('rb.zoom'),
        btn('zoom', 'zoom_out', t('rb.zoomOut'), {arg: -0.1, big: true, label: '−'}) +
        btn('zoom', 'crop_free', '100%', {arg: 0, big: true, label: '100%'}) +
        btn('zoom', 'zoom_in', t('rb.zoomIn'), {arg: 0.1, big: true, label: '+'}))
}

const TABS = [
  ['home', 'rb.tabHome', homeTab],
  ['insert', 'rb.tabInsert', insertTab],
  ['formulas', 'rb.tabFormulas', formulasTab],
  ['data', 'rb.tabData', dataTab],
  ['review', 'rb.tabReview', reviewTab],
  ['view', 'rb.tabView', viewTab]
]

const BAR_COLORS = [['blue', '#638EC6'], ['green', '#63BE7B'], ['red', '#F8696B'], ['orange', '#FFB628'], ['purple', '#B26ED0']]
const SCALES = [
  ['gyr', ['#63BE7B', '#FFEB84', '#F8696B']],
  ['ryg', ['#F8696B', '#FFEB84', '#63BE7B']],
  ['wr', ['#FFFFFF', '#F8696B']],
  ['wg', ['#FFFFFF', '#63BE7B']],
  ['bwr', ['#5A8AC6', '#FFFFFF', '#F8696B']]
]

/** Меню «Условное форматирование» с подменю, как в Excel. */
function cfMenuItems(emit) {
  const cf = (kind, arg) => () => emit('cf', {kind, arg})
  const sw = css => `<span class="cf-swatch" style="background:${css}"></span>`
  return [
    {label: t('cf.highlight'), icon: 'highlight', items: [
      {label: t('cf.k.greaterThan') + '…', onClick: cf('greaterThan')},
      {label: t('cf.k.lessThan') + '…', onClick: cf('lessThan')},
      {label: t('cf.k.between') + '…', onClick: cf('between')},
      {label: t('cf.k.equal') + '…', onClick: cf('equal')},
      {label: t('cf.k.text') + '…', onClick: cf('text')},
      {label: t('cf.k.duplicate') + '…', onClick: cf('duplicate')},
      {label: t('cf.k.blanks'), onClick: cf('blanks')}
    ]},
    {label: t('cf.topBottom'), icon: 'leaderboard', items: [
      {label: t('cf.k.top') + '…', onClick: cf('top')},
      {label: t('cf.k.topPct') + '…', onClick: cf('topPct')},
      {label: t('cf.k.bottom') + '…', onClick: cf('bottom')},
      {label: t('cf.k.bottomPct') + '…', onClick: cf('bottomPct')},
      {divider: true},
      {label: t('cf.k.aboveAverage'), onClick: cf('aboveAverage')},
      {label: t('cf.k.belowAverage'), onClick: cf('belowAverage')}
    ]},
    {label: t('cf.dataBars'), icon: 'bar_chart', items: BAR_COLORS.map(([k, c]) => ({
      label: sw(`linear-gradient(90deg,${c},${c}33)`) + escapeHtml(t('cf.color.' + k)), onClick: cf('dataBar', c)
    }))},
    {label: t('cf.colorScales'), icon: 'gradient', items: SCALES.map(([k, cols]) => ({
      label: sw(`linear-gradient(90deg,${cols.join(',')})`) + escapeHtml(t('cf.scale.' + k)), onClick: cf('colorScale', cols)
    }))},
    {label: t('cf.iconSets'), icon: 'traffic', items: [
      ...ICON_GROUPS.flatMap(([group, sets], gi) => [
        ...(gi ? [{divider: true}] : []),
        {header: t('cf.iconGroup.' + group)},
        ...sets.map(set => ({label: iconRow(set) + escapeHtml(t('cf.icon.' + set)), onClick: cf('iconSet', set)}))
      ]),
      {divider: true},
      {label: t('cf.icons.more') + '…', onClick: cf('iconSetCustom')}
    ]},
    {divider: true},
    {label: t('cf.k.formula') + '…', icon: 'functions', onClick: cf('formula')},
    {divider: true},
    {label: t('cf.manage') + '…', icon: 'rule', onClick: () => emit('cfManage')},
    {divider: true},
    {label: t('cf.clearSel'), icon: 'format_clear', onClick: () => emit('cfClear', 'selection')},
    {label: t('cf.clearSheet'), icon: 'delete_sweep', onClick: () => emit('cfClear', 'sheet')}
  ]
}

export class Toolbar extends ExcelComponent {
  static className = 'excel__toolbar'

  constructor($root, options) {
    super($root, {name: 'Toolbar', listeners: ['click', 'change', 'mousedown'], ...options})
    this.tab = 'home'
    this.fillColor = '#FFFF00'
    this.fontColor = '#FF0000'
    this.zoom = 1
  }

  toHTML() {
    const tabs = TABS.map(([key, label]) =>
      `<button class="rb-tab${key === this.tab ? ' active' : ''}" data-tab="${key}">${escapeHtml(t(label))}</button>`).join('')
    const body = TABS.find(x => x[0] === this.tab)[2]()
    return `<div class="rb-tabs">${tabs}</div><div class="rb-body">${body}</div>`
  }

  init() {
    super.init()
    this.$on('table:select', info => {
      this.info = info
      this.sync()
    })
    this.$on('table:zoom', z => {
      this.zoom = z
    })
  }

  rerender() {
    this.$root.html(this.toHTML())
    this.sync()
  }

  /** Подсветка кнопок и значения списков по стилю активной ячейки. */
  sync() {
    const info = this.info
    if (!info) return
    const st = info.style || {}
    const root = this.$root.$el
    const deco = st.textDecoration || ''
    const align = st.textAlign
    const v = st.verticalAlign || 'bottom'
    const state = {
      'bold': st.fontWeight === 'bold',
      'italic': st.fontStyle === 'italic',
      'underline': deco.includes('underline'),
      'strike': deco.includes('line-through'),
      'h-left': align === 'left',
      'h-center': align === 'center',
      'h-right': align === 'right',
      'v-top': v === 'top',
      'v-middle': v === 'middle',
      'v-bottom': v === 'bottom',
      'wrap': !!st.wrap,
      'merged': !!info.merged,
      'grid': !info.hideGrid,
      'filter': !!info.filter
    }
    root.querySelectorAll('[data-toggle]').forEach(el => {
      el.classList.toggle('active', !!state[el.dataset.toggle])
    })
    const font = root.querySelector('[data-select="fontFamily"]')
    if (font && document.activeElement !== font) {
      const fam = st.fontFamily || 'Calibri'
      if (![...font.options].some(o => o.value === fam)) {
        font.insertAdjacentHTML('beforeend', `<option value="${escapeHtml(fam)}">${escapeHtml(fam)}</option>`)
      }
      font.value = fam
    }
    const size = root.querySelector('[data-select="fontSize"]')
    if (size && document.activeElement !== size) {
      const pt = String(st.fontSize ? Math.round(parseFloat(st.fontSize) * (/px$/.test(st.fontSize) ? 0.75 : 1) * 2) / 2 : 11)
      if (![...size.options].some(o => o.value === pt)) {
        size.insertAdjacentHTML('beforeend', `<option value="${pt}">${pt}</option>`)
      }
      size.value = pt
    }
    const fmt = root.querySelector('[data-select="numFmt"]')
    if (fmt && document.activeElement !== fmt) {
      const k = formatKind(st.numFmt)
      fmt.value = FORMATS.includes(k) ? k : 'custom'
    }
  }

  emit(cmd, arg) {
    this.$emit('cmd', cmd, arg)
  }

  // не даём кнопкам ленты забирать фокус у таблицы
  onMousedown(e) {
    if (e.target.closest('button')) e.preventDefault()
  }

  onChange(e) {
    const sel = e.target.dataset.select
    if (!sel) return
    const v = e.target.value
    if (sel === 'fontFamily') this.emit('style', {fontFamily: v === 'Calibri' ? undefined : v})
    else if (sel === 'fontSize') this.emit('style', {fontSize: v + 'pt'})
    else if (sel === 'numFmt') {
      if (v === 'custom') this.emit('customFormat')
      else this.emit('numFmt', presetFormat(v))
    }
  }

  menuAt(el, items) {
    const r = el.getBoundingClientRect()
    showContextMenu(r.left, r.bottom + 2, items)
  }

  onClick(event) {
    const tabEl = event.target.closest('[data-tab]')
    if (tabEl) {
      this.tab = tabEl.dataset.tab
      this.rerender()
      return
    }
    const el = event.target.closest('[data-cmd]')
    if (!el) return
    const cmd = el.dataset.cmd
    let arg = el.dataset.arg !== undefined ? JSON.parse(el.dataset.arg) : undefined
    switch (cmd) {
      case 'borderMenu': {
        const b = (mode, icon) => ({label: t('border.' + mode), icon, onClick: () => this.emit('border', {mode})})
        this.menuAt(el, [
          b('bottom', 'border_bottom'), b('top', 'border_top'), b('left', 'border_left'), b('right', 'border_right'),
          {divider: true},
          b('all', 'border_all'), b('outer', 'border_outer'), b('thickOuter', 'border_style'), b('inner', 'border_inner'),
          {divider: true},
          b('none', 'border_clear')
        ])
        return
      }
      case 'fillColor':
        showColorPicker(el, {allowNone: true, onPick: c => {
          if (c) {
            this.fillColor = c
            this.$root.$el.querySelector('[data-swatch="fill"]').style.background = c
          }
          this.emit('style', {backgroundColor: c || undefined})
        }})
        return
      case 'fontColor':
        showColorPicker(el, {allowNone: true, noneLabel: t('color.auto'), onPick: c => {
          if (c) {
            this.fontColor = c
            this.$root.$el.querySelector('[data-swatch="font"]').style.background = c
          }
          this.emit('style', {color: c || undefined})
        }})
        return
      case 'autosumMenu':
        this.menuAt(el, ['SUM', 'AVERAGE', 'COUNT', 'MAX', 'MIN'].map(fn => ({
          label: t('autosum.' + fn), hint: fn, onClick: () => this.emit('autosum', fn)
        })))
        return
      case 'clearMenu':
        this.menuAt(el, [
          {label: t('clear.all'), icon: 'delete_sweep', onClick: () => this.emit('clear', 'all')},
          {label: t('menu.clearFormats'), icon: 'format_clear', onClick: () => this.emit('clear', 'formats')},
          {label: t('menu.clearContents'), icon: 'backspace', onClick: () => this.emit('clear', 'contents')}
        ])
        return
      case 'sortMenu':
        this.menuAt(el, [
          {label: t('menu.sortAsc'), icon: 'arrow_upward', onClick: () => this.emit('sort', true)},
          {label: t('menu.sortDesc'), icon: 'arrow_downward', onClick: () => this.emit('sort', false)}
        ])
        return
      case 'fillMenu':
        this.menuAt(el, [
          {label: t('rb.fillDown'), icon: 'south', hint: 'Ctrl+D', onClick: () => this.emit('fill', 'down')},
          {label: t('rb.fillRight'), icon: 'east', hint: 'Ctrl+R', onClick: () => this.emit('fill', 'right')}
        ])
        return
      case 'insertMenu':
        this.menuAt(el, [
          {label: t('menu.insertRowsAbove', {n: ''}).trim(), icon: 'table_rows', onClick: () => this.emit('insertRows', 'above')},
          {label: t('menu.insertColsLeft', {n: ''}).trim(), icon: 'view_week', onClick: () => this.emit('insertCols', 'left')}
        ])
        return
      case 'deleteMenu':
        this.menuAt(el, [
          {label: t('menu.deleteRows', {n: ''}).trim(), danger: true, onClick: () => this.emit('deleteRows')},
          {label: t('menu.deleteCols', {n: ''}).trim(), danger: true, onClick: () => this.emit('deleteCols')}
        ])
        return
      case 'chartMore':
        this.menuAt(el, [
          {label: escapeHtml(t('chart.barStacked')), icon: 'stacked_bar_chart', onClick: () => this.emit('chart', 'bar:stacked')},
          {label: escapeHtml(t('chart.barPercent')), icon: 'stacked_bar_chart', onClick: () => this.emit('chart', 'bar:percent')},
          {label: escapeHtml(t('chart.hbar')), icon: 'align_horizontal_left', onClick: () => this.emit('chart', 'hbar')},
          {label: escapeHtml(t('chart.hbarStacked')), icon: 'align_horizontal_left', onClick: () => this.emit('chart', 'hbar:stacked')},
          {divider: true},
          {label: escapeHtml(t('chart.area')), icon: 'area_chart', onClick: () => this.emit('chart', 'area')},
          {label: escapeHtml(t('chart.areaStacked')), icon: 'area_chart', onClick: () => this.emit('chart', 'area:stacked')},
          {divider: true},
          {label: escapeHtml(t('chart.scatter')), icon: 'scatter_plot', onClick: () => this.emit('chart', 'scatter')},
          {label: escapeHtml(t('chart.doughnut')), icon: 'donut_large', onClick: () => this.emit('chart', 'doughnut')}
        ])
        return
      case 'cfMenu':
        this.menuAt(el, cfMenuItems((c, a) => this.emit(c, a)))
        return
      case 'freezeMenu':
        this.menuAt(el, [
          {label: t('freeze.panes'), icon: 'ac_unit', onClick: () => this.emit('freeze', 'panes')},
          {label: t('freeze.row'), icon: 'border_top', onClick: () => this.emit('freeze', 'row')},
          {label: t('freeze.col'), icon: 'border_left', onClick: () => this.emit('freeze', 'col')},
          {divider: true},
          {label: t('menu.unfreeze'), icon: 'clear', onClick: () => this.emit('freeze', 'none')}
        ])
        return
      case 'numFmt':
        if (arg === '@currency') arg = presetFormat('currency')
        this.emit('numFmt', arg)
        return
      case 'zoom':
        this.emit('zoom', arg === 0 ? 1 : this.zoom + arg)
        return
      case 'insertFunction':
        this.$emit('formula:openPanel')
        return
      case 'now':
        this.emit('nowDate')
        return
      case 'import':
        this.$emit('header:import')
        return
      case 'export':
        this.$emit('header:export', arg)
        return
      default:
        this.emit(cmd, arg)
    }
  }
}
