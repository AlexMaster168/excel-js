// Диалоги функций Excel: примечание, проверка данных, правило условного
// форматирования, имена (определить / диспетчер имён).

import {escapeHtml} from '@core/utils'
import {modal} from '@/components/dialog/promptDialog'
import {t} from '@/i18n'
import {ICON_SETS, defaultThresholds, iconSvg} from '@core/format/icons'

const OPERATORS = ['between', 'notBetween', 'equal', 'notEqual', 'greaterThan', 'lessThan',
  'greaterThanOrEqual', 'lessThanOrEqual']

/** Готовые стили подсветки, как в Excel. */
export const CF_PRESETS = [
  {key: 'lightRed', style: {backgroundColor: '#FFC7CE', color: '#9C0006'}},
  {key: 'yellow', style: {backgroundColor: '#FFEB9C', color: '#9C5700'}},
  {key: 'green', style: {backgroundColor: '#C6EFCE', color: '#006100'}},
  {key: 'redFill', style: {backgroundColor: '#FFC7CE'}},
  {key: 'redText', style: {color: '#9C0006'}},
  {key: 'bold', style: {fontWeight: 'bold'}}
]

const buttons = (extra = '') => `
  <div class="dialog__buttons">
    ${extra}
    <span class="dialog__spacer"></span>
    <button type="button" class="dialog__btn" data-cancel>${escapeHtml(t('dialog.cancel'))}</button>
    <button type="submit" class="dialog__btn dialog__btn--primary">${escapeHtml(t('dialog.ok'))}</button>
  </div>`

const opt = (value, label, current) =>
  `<option value="${escapeHtml(value)}"${value === current ? ' selected' : ''}>${escapeHtml(label)}</option>`

const sameStyle = (a = {}, b = {}) => {
  const keys = new Set([...Object.keys(a), ...Object.keys(b)])
  return [...keys].every(k => String(a[k] ?? '').toLowerCase() === String(b[k] ?? '').toLowerCase())
}

/** Список готовых стилей; current — стиль редактируемого правила (не из списка — пункт «текущий»). */
function presetSelect(name = 'preset', current) {
  const hit = current ? CF_PRESETS.findIndex(p => sameStyle(p.style, current)) : -1
  const css = st => Object.entries(st).map(([k, v]) => `${k.replace(/[A-Z]/g, m => '-' + m.toLowerCase())}:${v}`).join(';')
  return `<select class="dialog__input" name="${name}">` +
    (current && hit < 0 ? `<option value="cur" style="${escapeHtml(css(current))}" selected>${escapeHtml(t('cf.preset.current'))}</option>` : '') +
    CF_PRESETS.map((p, i) =>
      `<option value="${i}" style="${escapeHtml(css(p.style))}"${i === hit ? ' selected' : ''}>${escapeHtml(t('cf.preset.' + p.key))}</option>`
    ).join('') + '</select>'
}

/** Цвета гистограмм и шкал (для редактирования правил). */
export const BAR_COLORS = [['blue', '#638EC6'], ['green', '#63BE7B'], ['red', '#F8696B'], ['orange', '#FFB628'], ['purple', '#B26ED0']]

/** Типы правил для «Создать правило». */
export const CF_KINDS = ['greaterThan', 'lessThan', 'between', 'equal', 'notEqual', 'greaterThanOrEqual', 'lessThanOrEqual',
  'text', 'duplicate', 'top', 'bottom', 'topPct', 'bottomPct', 'aboveAverage', 'belowAverage', 'blanks', 'formula',
  'dataBar', 'colorScale', 'iconSet']

/** Выбор типа нового правила: Promise<kind|null>. */
export function cfKindDialog() {
  return new Promise(resolve => {
    modal(`
      <div class="dialog__title">${escapeHtml(t('cf.newRule'))}</div>
      <div class="dialog__grid">${row(t('cf.ruleType'), `<select class="dialog__input" name="kind" size="10">${CF_KINDS.map((k, i) =>
        `<option value="${k}"${i ? '' : ' selected'}>${escapeHtml(t(k === 'iconSet' ? 'cf.iconSets' : k === 'dataBar' ? 'cf.dataBars' : k === 'colorScale' ? 'cf.colorScales' : 'cf.k.' + k))}</option>`).join('')}</select>`)}</div>
      ${buttons()}`,
    o => resolve(o.querySelector('[name=kind]').value), () => resolve(null), 'select')
  })
}

const row = (label, control, cls = '') =>
  `<label class="dialog__row ${cls}"><span class="dialog__label">${escapeHtml(label)}</span>${control}</label>`

/** Текст примечания: Promise<string|null> (пустая строка — удалить). */
export function noteDialog(title, text = '') {
  return new Promise(resolve => {
    modal(`
      <div class="dialog__title">${escapeHtml(title)}</div>
      <textarea class="dialog__textarea" rows="5" name="note">${escapeHtml(text)}</textarea>
      ${buttons()}`,
    o => resolve(o.querySelector('[name=note]').value), () => resolve(null), 'textarea')
  })
}

/**
 * Проверка данных. Promise<{rule}|'clear'|null>.
 * current — текущее правило ячейки (DataValidation) или undefined.
 */
export function validationDialog(current) {
  const cur = current || {type: 'any', operator: 'between', formula1: '', allowBlank: true, errorStyle: 'stop'}
  const types = ['any', 'whole', 'decimal', 'list', 'date', 'time', 'textLength', 'custom']
  return new Promise(resolve => {
    const overlay = modal(`
      <div class="dialog__title">${escapeHtml(t('dv.title'))}</div>
      <div class="dialog__grid">
        ${row(t('dv.allow'), `<select class="dialog__input" name="type">${types.map(k => opt(k, t('dv.' + k), cur.type)).join('')}</select>`)}
        ${row(t('dv.data'), `<select class="dialog__input" name="operator">${OPERATORS.map(k => opt(k, t('op.' + k), cur.operator || 'between')).join('')}</select>`, 'dv-op')}
        ${row(t('dv.min'), `<input class="dialog__input" name="formula1" value="${escapeHtml(cur.formula1 || '')}">`, 'dv-f1')}
        ${row(t('dv.max'), `<input class="dialog__input" name="formula2" value="${escapeHtml(cur.formula2 || '')}">`, 'dv-f2')}
        <label class="dialog__check"><input type="checkbox" name="allowBlank"${cur.allowBlank !== false ? ' checked' : ''}> ${escapeHtml(t('dv.ignoreBlank'))}</label>
        <div class="dialog__sep">${escapeHtml(t('dv.inputMsg'))}</div>
        ${row(t('dv.message'), `<input class="dialog__input" name="prompt" value="${escapeHtml(cur.prompt || '')}">`)}
        <div class="dialog__sep">${escapeHtml(t('dv.errorAlert'))}</div>
        ${row(t('dv.errorStyle'), `<select class="dialog__input" name="errorStyle">${['stop', 'warning', 'information'].map(k => opt(k, t('dv.' + k), cur.errorStyle || 'stop')).join('')}</select>`)}
        ${row(t('dv.errorTitle'), `<input class="dialog__input" name="errorTitle" value="${escapeHtml(cur.errorTitle || '')}">`)}
        ${row(t('dv.message'), `<input class="dialog__input" name="error" value="${escapeHtml(cur.error || '')}">`)}
      </div>
      <div class="dialog__hint" data-hint></div>
      ${buttons(`<button type="button" class="dialog__btn" data-alt="clear">${escapeHtml(t('dv.clearAll'))}</button>`)}`,
    (o, alt) => {
      if (alt === 'clear') return resolve('clear')
      const f = name => o.querySelector(`[name=${name}]`)
      const type = f('type').value
      if (type === 'any') return resolve('clear')
      const rule = {
        type,
        formula1: f('formula1').value.trim(),
        allowBlank: f('allowBlank').checked,
        errorStyle: f('errorStyle').value
      }
      if (!['list', 'custom'].includes(type)) {
        rule.operator = f('operator').value
        if (['between', 'notBetween'].includes(rule.operator)) rule.formula2 = f('formula2').value.trim()
      }
      for (const k of ['prompt', 'errorTitle', 'error']) {
        const v = f(k).value.trim()
        if (v) rule[k] = v
      }
      resolve({rule})
    }, () => resolve(null), 'select', 'dialog--wide')
    // поля зависят от типа и оператора
    const form = overlay.querySelector('form')
    const sync = () => {
      const type = form.querySelector('[name=type]').value
      const op = form.querySelector('[name=operator]').value
      const two = ['between', 'notBetween'].includes(op)
      const plain = ['list', 'custom', 'any'].includes(type)
      form.querySelector('.dv-op').hidden = plain
      form.querySelector('.dv-f1').hidden = type === 'any'
      form.querySelector('.dv-f2').hidden = plain || !two
      const label = form.querySelector('.dv-f1 .dialog__label')
      label.textContent = type === 'list' ? t('dv.source') : type === 'custom' ? t('dv.formula') : two ? t('dv.min') : t('dv.value')
      form.querySelector('[data-hint]').textContent = type === 'list' ? t('dv.sourceHint') : type === 'custom' ? t('dv.formulaHint') : ''
    }
    form.addEventListener('change', sync)
    sync()
  })
}

/**
 * Правило условного форматирования для подсветки. kind: greaterThan | lessThan |
 * between | equal | text | duplicate | top | bottom | topPct | bottomPct | formula.
 * Promise<CFRule|null>.
 */
export function cfRuleDialog(kind, defaults = {}) {
  const value = (name, v = '') => `<input class="dialog__input" name="${name}" value="${escapeHtml(v)}">`
  const colorInput = (name, v) => `<input class="dialog__input dialog__color" type="color" name="${name}" value="${escapeHtml(v)}">`
  let body
  let noStyle = false
  switch (kind) {
    case 'style':
      body = ''
      break
    case 'dataBar':
      noStyle = true
      body = row(t('cf.barColor'), colorInput('a', defaults.a || '#638EC6')) + row(t('cf.negColor'), colorInput('b', defaults.b || '#FF0000'))
      break
    case 'colorScale': {
      noStyle = true
      const cols = defaults.colors || ['#F8696B', '#FFEB84', '#63BE7B']
      body = row(t('cf.minColor'), colorInput('c0', cols[0])) +
        row(t('cf.midColor'), `<span class="dialog__inline">${colorInput('c1', cols.length > 2 ? cols[1] : '#FFEB84')}<label class="dialog__check"><input type="checkbox" name="three"${cols.length > 2 ? ' checked' : ''}> ${escapeHtml(t('cf.useMid'))}</label></span>`) +
        row(t('cf.maxColor'), colorInput('c2', cols[cols.length - 1]))
      break
    }
    case 'between':
    case 'notBetween':
      body = row(t('cf.from'), value('a', defaults.a)) + row(t('cf.to'), value('b', defaults.b))
      break
    case 'aboveAverage':
    case 'belowAverage':
    case 'blanks':
      body = ''
      break
    case 'duplicate':
      body = row(t('cf.values'), `<select class="dialog__input" name="mode">${opt('dup', t('cf.duplicate'), defaults.mode || 'dup')}${opt('uniq', t('cf.unique'), defaults.mode)}</select>`)
      break
    case 'top':
    case 'bottom':
    case 'topPct':
    case 'bottomPct':
      body = row(t(kind.endsWith('Pct') ? 'cf.percent' : 'cf.count'), `<input class="dialog__input" type="number" min="1" name="a" value="${escapeHtml(defaults.a || '10')}">`)
      break
    case 'formula':
      body = row(t('cf.formula'), value('a', defaults.a || '=')) + `<div class="dialog__hint">${escapeHtml(t('cf.formulaHint'))}</div>`
      break
    default:
      body = row(t(kind === 'text' ? 'cf.text' : 'cf.value'), value('a', defaults.a))
  }
  return new Promise(resolve => {
    modal(`
      <div class="dialog__title">${escapeHtml(defaults.title || t(kind === 'dataBar' ? 'cf.dataBars' : kind === 'colorScale' ? 'cf.colorScales' : kind === 'style' ? 'cf.style' : 'cf.k.' + kind))}</div>
      <div class="dialog__grid">
        ${body}
        ${noStyle ? '' : row(t('cf.style'), presetSelect('preset', defaults.style))}
      </div>
      ${buttons()}`,
    o => {
      const get = n => o.querySelector(`[name=${n}]`)?.value.trim() ?? ''
      const p = get('preset')
      const style = p === 'cur' ? {...defaults.style} : {...CF_PRESETS[+p]?.style}
      const a = get('a')
      switch (kind) {
        case 'style':
          return resolve({...defaults.rule, style})
        case 'dataBar':
          return resolve({type: 'dataBar', color: a.toUpperCase(), negativeColor: get('b').toUpperCase()})
        case 'colorScale': {
          const three = o.querySelector('[name=three]').checked
          return resolve({type: 'colorScale', colors: (three ? ['c0', 'c1', 'c2'] : ['c0', 'c2']).map(n => get(n).toUpperCase())})
        }
        case 'aboveAverage':
        case 'belowAverage':
          return resolve({type: 'aboveAverage', below: kind === 'belowAverage', style})
        case 'blanks':
          return resolve({type: 'blanks', ...(defaults.rule?.not ? {not: true} : {}), style})
        case 'between':
        case 'notBetween':
          return resolve(a === '' ? null : {type: 'cellIs', operator: kind, formula1: a, formula2: get('b') || a, style})
        case 'text':
          return resolve(a === '' ? null : {type: 'containsText', operator: defaults.rule?.operator || 'containsText', text: a, style})
        case 'duplicate':
          return resolve({type: 'duplicateValues', unique: get('mode') === 'uniq', style})
        case 'top':
        case 'bottom':
        case 'topPct':
        case 'bottomPct':
          return resolve({
            type: 'top10', rank: Math.max(1, +a || 10),
            percent: kind.endsWith('Pct'), bottom: kind.startsWith('bottom'), style
          })
        case 'formula':
          return resolve(a === '' || a === '=' ? null : {type: 'expression', formula: a.startsWith('=') ? a : '=' + a, style})
        default:
          // остальные операторы сравнения: больше, меньше, равно, не равно, ≥, ≤
          return resolve(OPERATORS.includes(kind) && a !== '' ? {type: 'cellIs', operator: kind, formula1: a, style} : null)
      }
    }, () => resolve(null), 'input,select', 'dialog--wide')
  })
}

/** Определить имя: Promise<{name, ref}|null>. */
export function defineNameDialog(name, ref) {
  return new Promise(resolve => {
    modal(`
      <div class="dialog__title">${escapeHtml(t('names.define'))}</div>
      <div class="dialog__grid">
        ${row(t('names.name'), `<input class="dialog__input" name="name" value="${escapeHtml(name)}">`)}
        ${row(t('names.ref'), `<input class="dialog__input" name="ref" value="${escapeHtml('=' + ref)}">`)}
      </div>
      <div class="dialog__hint">${escapeHtml(t('names.hint'))}</div>
      ${buttons()}`,
    o => {
      const n = o.querySelector('[name=name]').value.trim()
      const r = o.querySelector('[name=ref]').value.trim().replace(/^=/, '')
      resolve(n && r ? {name: n, ref: r} : null)
    }, () => resolve(null), '[name=name]', 'dialog--wide')
  })
}

/** Диспетчер имён: правка, удаление, добавление. Promise<NamedRange[]|null>. */
export function nameManagerDialog(names, newRef) {
  const line = (n, i) => `
    <tr data-row="${i}">
      <td><input class="dialog__input" name="name" value="${escapeHtml(n.name)}"></td>
      <td><input class="dialog__input" name="ref" value="${escapeHtml(n.ref ? '=' + n.ref : '')}"></td>
      <td><button type="button" class="nm-del" title="${escapeHtml(t('names.delete'))}"><i class="material-icons">delete</i></button></td>
    </tr>`
  return new Promise(resolve => {
    const overlay = modal(`
      <div class="dialog__title">${escapeHtml(t('names.manager'))}</div>
      <div class="nm-wrap"><table class="nm-table">
        <thead><tr><th>${escapeHtml(t('names.name'))}</th><th>${escapeHtml(t('names.ref'))}</th><th></th></tr></thead>
        <tbody>${names.map(line).join('')}</tbody>
      </table>
      <div class="nm-empty"${names.length ? ' hidden' : ''}>${escapeHtml(t('names.empty'))}</div></div>
      <div class="dialog__hint">${escapeHtml(t('names.hint'))}</div>
      ${buttons(`<button type="button" class="dialog__btn" data-add><i class="material-icons">add</i> ${escapeHtml(t('names.new'))}</button>`)}`,
    o => {
      const list = [...o.querySelectorAll('tbody tr')].map(tr => ({
        name: tr.querySelector('[name=name]').value.trim(),
        ref: tr.querySelector('[name=ref]').value.trim().replace(/^=/, '')
      })).filter(n => n.name && n.ref)
      resolve(list)
    }, () => resolve(null), null, 'dialog--wide')
    const form = overlay.querySelector('form')
    const body = form.querySelector('tbody')
    form.addEventListener('click', e => {
      if (e.target.closest('.nm-del')) {
        e.target.closest('tr').remove()
        form.querySelector('.nm-empty').hidden = !!body.children.length
      } else if (e.target.closest('[data-add]')) {
        body.insertAdjacentHTML('beforeend', line({name: '', ref: newRef}, body.children.length))
        form.querySelector('.nm-empty').hidden = true
        body.lastElementChild.querySelector('input').focus()
      }
    })
  })
}

// ---------------- наборы значков ----------------

/** Группы наборов значков, как в меню Excel. */
export const ICON_GROUPS = [
  ['directional', ['3Arrows', '3ArrowsGray', '4Arrows', '4ArrowsGray', '5Arrows', '5ArrowsGray']],
  ['shapes', ['3TrafficLights1', '3Signs', '4TrafficLights']],
  ['indicators', ['3Symbols', '3Symbols2', '3Flags']],
  ['ratings', ['4Rating', '5Rating', '5Quarters']]
]

/** Значки набора от лучшего к худшему (так их показывает Excel). */
export function iconRow(set, size = 16) {
  const n = ICON_SETS[set].length
  return `<span class="cf-icons">${Array.from({length: n}, (_, i) => iconSvg(set, n - 1 - i, size)).join('')}</span>`
}

/**
 * Настройка набора значков: Promise<CFRule|null>.
 * defaults — {set, kind, thresholds, reverse, showValue}.
 */
export function iconSetDialog(defaults = {}) {
  let set = defaults.set || '3Arrows'
  const sets = ICON_GROUPS.flatMap(g => g[1])
  return new Promise(resolve => {
    const overlay = modal(`
      <div class="dialog__title">${escapeHtml(t('cf.icons.title'))}</div>
      <div class="dialog__grid">
        ${row(t('cf.icons.style'), `<select class="dialog__input" name="set">${sets.map(s => opt(s, t('cf.icon.' + s), set)).join('')}</select>`)}
        ${row(t('cf.icons.type'), `<select class="dialog__input" name="kind">${['percent', 'number', 'percentile'].map(k => opt(k, t('cf.icons.kind.' + k), defaults.kind || 'percent')).join('')}</select>`)}
        <div class="icon-rules" data-rules></div>
        <label class="dialog__check"><input type="checkbox" name="reverse"${defaults.reverse ? ' checked' : ''}> ${escapeHtml(t('cf.icons.reverse'))}</label>
        <label class="dialog__check"><input type="checkbox" name="only"${defaults.showValue === false ? ' checked' : ''}> ${escapeHtml(t('cf.icons.only'))}</label>
      </div>
      ${buttons()}`,
    o => {
      const kind = o.querySelector('[name=kind]').value
      const th = [...o.querySelectorAll('[data-th]')].map(i => Number(String(i.value).replace(',', '.')))
      const n = ICON_SETS[set].length
      // поля идут сверху вниз (от большего порога), в правиле — по возрастанию
      const thresholds = th.reverse()
      const ok = thresholds.length === n - 1 && thresholds.every(Number.isFinite)
      resolve({
        type: 'iconSet', set,
        ...(ok ? {thresholds, kind} : {}),
        ...(o.querySelector('[name=reverse]').checked ? {reverse: true} : {}),
        ...(o.querySelector('[name=only]').checked ? {showValue: false} : {})
      })
    }, () => resolve(null), 'select', 'dialog--wide')
    const box = overlay.querySelector('[data-rules]')
    const draw = keep => {
      const n = ICON_SETS[set].length
      const th = keep && defaults.thresholds && defaults.thresholds.length === n - 1 ? defaults.thresholds : defaultThresholds(n)
      const rev = overlay.querySelector('[name=reverse]').checked
      let html = ''
      for (let i = n - 1; i >= 0; i--) {
        const icon = iconSvg(set, rev ? n - 1 - i : i, 18)
        html += `<div class="icon-rules__row">${icon}` + (i > 0
          ? `<span>${escapeHtml(t('cf.icons.when'))} ≥</span><input class="dialog__input" data-th value="${th[i - 1]}">`
          : `<span>${escapeHtml(t('cf.icons.otherwise'))}</span>`) + '</div>'
      }
      box.innerHTML = html
    }
    draw(true)
    overlay.querySelector('[name=set]').addEventListener('change', e => {
      set = e.target.value
      draw(false)
    })
    overlay.querySelector('[name=reverse]').addEventListener('change', () => {
      const vals = [...box.querySelectorAll('[data-th]')].map(i => i.value)
      draw(false)
      box.querySelectorAll('[data-th]').forEach((i, k) => (i.value = vals[k]))
    })
  })
}

// ---------------- пользовательский автофильтр ----------------

const TEXT_OPS = ['equal', 'notEqual', 'beginsWith', 'notBeginsWith', 'endsWith', 'notEndsWith', 'contains', 'notContains']
const NUM_OPS = ['equal', 'notEqual', 'greaterThan', 'greaterThanOrEqual', 'lessThan', 'lessThanOrEqual']

/** Операторы для меню «Числовые/Текстовые фильтры» (between — два условия через И). */
export function filterMenuOps(kind) {
  return kind === 'text'
    ? ['equal', 'notEqual', 'beginsWith', 'endsWith', 'contains', 'notContains']
    : ['equal', 'notEqual', 'greaterThan', 'greaterThanOrEqual', 'lessThan', 'lessThanOrEqual', 'between']
}

/**
 * Окно «Пользовательский автофильтр»: Promise<{and, items}|null>.
 * kind — text|number|date; op — оператор, выбранный в меню; current — текущий отбор.
 */
export function customFilterDialog({title, kind, op, current}) {
  const ops = kind === 'text' ? [...TEXT_OPS, ...NUM_OPS.slice(2)] : [...NUM_OPS, ...TEXT_OPS.slice(2)]
  let items = current?.items?.length ? current.items : []
  let and = current ? current.and : true
  if (op === 'between') {
    items = [{op: 'greaterThanOrEqual', value: ''}, {op: 'lessThanOrEqual', value: ''}]
    and = true
  } else if (op) {
    items = [{op, value: ''}]
  }
  const first = items[0] || {op: kind === 'text' ? 'contains' : 'greaterThan', value: ''}
  const second = items[1] || {op: '', value: ''}
  const select = (name, cur, allowEmpty) => `<select class="dialog__input" name="${name}">` +
    (allowEmpty ? opt('', '', cur) : '') +
    ops.map(o => opt(o, t('filter.op.' + o), cur)).join('') + '</select>'
  const value = (name, v) => `<input class="dialog__input" name="${name}" value="${escapeHtml(v)}">`
  return new Promise(resolve => {
    modal(`
      <div class="dialog__title">${escapeHtml(t('filter.custom'))}</div>
      <div class="dialog__text">${escapeHtml(t('filter.showRows', {name: title}))}</div>
      <div class="cfilter">
        ${select('op1', first.op, false)}${value('v1', first.value)}
        <div class="cfilter__join">
          <label class="dialog__check"><input type="radio" name="join" value="and"${and ? ' checked' : ''}> ${escapeHtml(t('filter.and'))}</label>
          <label class="dialog__check"><input type="radio" name="join" value="or"${and ? '' : ' checked'}> ${escapeHtml(t('filter.or'))}</label>
        </div>
        ${select('op2', second.op, true)}${value('v2', second.value)}
      </div>
      <div class="dialog__hint">${escapeHtml(t('filter.wildcards'))}</div>
      ${buttons()}`,
    o => {
      const get = n => o.querySelector(`[name=${n}]`).value
      const list = [[get('op1'), get('v1')], [get('op2'), get('v2')]]
          .filter(([op, v]) => op && (v.trim() !== '' || op === 'equal' || op === 'notEqual'))
          .map(([op, v]) => ({op, value: v.trim()}))
      resolve(list.length ? {and: o.querySelector('[name=join]:checked').value === 'and', items: list} : null)
    }, () => resolve(null), '[name=v1]', 'dialog--wide')
  })
}

// ---------------- диспетчер правил условного форматирования ----------------

const OP_SIGN = {
  greaterThan: '>', lessThan: '<', greaterThanOrEqual: '≥', lessThanOrEqual: '≤', equal: '=', notEqual: '≠'
}

/** Короткое описание правила для списка. */
export function describeRule(rule) {
  switch (rule.type) {
    case 'cellIs':
      if (rule.operator === 'between' || rule.operator === 'notBetween') {
        return t('cf.desc.' + rule.operator, {a: rule.formula1, b: rule.formula2 ?? rule.formula1})
      }
      return t('cf.desc.cellIs', {op: OP_SIGN[rule.operator] || rule.operator, a: rule.formula1})
    case 'containsText': return t('cf.desc.text.' + rule.operator, {text: rule.text})
    case 'top10': return t('cf.desc.' + (rule.bottom ? 'bottom' : 'top'), {n: rule.rank + (rule.percent ? '%' : '')})
    case 'aboveAverage': return t(rule.below ? 'cf.k.belowAverage' : 'cf.k.aboveAverage')
    case 'duplicateValues': return t(rule.unique ? 'cf.desc.unique' : 'cf.desc.duplicate')
    case 'blanks': return t(rule.not ? 'cf.desc.notBlanks' : 'cf.k.blanks')
    case 'expression': return t('cf.desc.formula', {f: rule.formula})
    case 'colorScale': return t('cf.desc.scale', {n: rule.colors.length})
    case 'dataBar': return t('cf.dataBars')
    case 'iconSet': return t('cf.iconSets') + ': ' + t('cf.icon.' + rule.set)
    default: return rule.type
  }
}

/** Образец оформления правила. */
export function rulePreview(rule) {
  if (rule.type === 'colorScale') return `<span class="cfm-sample" style="background:linear-gradient(90deg,${rule.colors.join(',')})"></span>`
  if (rule.type === 'dataBar') return `<span class="cfm-sample" style="background:linear-gradient(90deg,${rule.color},${rule.color}33)"></span>`
  if (rule.type === 'iconSet') return iconRow(rule.set, 14)
  const css = Object.entries(rule.style || {}).map(([k, v]) => `${k.replace(/[A-Z]/g, m => '-' + m.toLowerCase())}:${v}`).join(';')
  return `<span class="cfm-sample cfm-text" style="${escapeHtml(css)}">AaBbCc</span>`
}

/**
 * «Управление правилами». rules — весь список листа; inSel(cf) — правило задевает выделение.
 * Promise<{list, edit?: number, add?: true}|null>: edit/add — закрыть окно и открыть редактор.
 */
export function cfManagerDialog({rules, scope = 'selection', inSel, rangeText, parseRange, focus}) {
  let list = rules.map(r => ({...r}))
  let current = scope
  return new Promise(resolve => {
    const overlay = modal(`
      <div class="dialog__title">${escapeHtml(t('cf.manager'))}</div>
      <div class="cfm-top">
        ${row(t('cf.showFor'), `<select class="dialog__input" name="scope">${opt('selection', t('cf.scopeSel'), current)}${opt('sheet', t('cf.scopeSheet'), current)}</select>`)}
        <button type="button" class="dialog__btn" data-act="add"><i class="material-icons">add</i> ${escapeHtml(t('cf.newRule'))}</button>
      </div>
      <div class="cfm-wrap"><table class="cfm-table">
        <thead><tr><th>${escapeHtml(t('cf.rule'))}</th><th>${escapeHtml(t('cf.format'))}</th><th>${escapeHtml(t('cf.appliesTo'))}</th><th></th></tr></thead>
        <tbody data-rows></tbody>
      </table></div>
      <div class="dialog__hint">${escapeHtml(t('cf.priorityHint'))}</div>
      ${buttons()}`,
    o => {
      // диапазоны из полей ввода
      for (const input of o.querySelectorAll('[data-range]')) {
        const g = parseRange(input.value)
        if (g) list[+input.dataset.range] = {...list[+input.dataset.range], range: g}
      }
      resolve({list})
    }, () => resolve(null), 'select', 'dialog--wide cfm-dialog')
    const body = overlay.querySelector('[data-rows]')
    const syncRanges = () => {
      for (const input of body.querySelectorAll('[data-range]')) {
        const g = parseRange(input.value)
        if (g) list[+input.dataset.range] = {...list[+input.dataset.range], range: g}
      }
    }
    const draw = () => {
      const shown = list.map((cf, i) => [cf, i]).filter(([cf]) => current === 'sheet' || inSel(cf))
      body.innerHTML = shown.length
        ? shown.map(([cf, i], k) => `<tr data-i="${i}"${i === focus ? ' class="cfm-focus"' : ''}>
            <td>${escapeHtml(describeRule(cf.rule))}</td>
            <td>${rulePreview(cf.rule)}</td>
            <td><input class="dialog__input cfm-range" data-range="${i}" value="${escapeHtml(rangeText(cf.range))}"></td>
            <td class="cfm-acts">
              <button type="button" class="cfm-btn" data-act="up" title="${escapeHtml(t('cf.up'))}"${k === 0 ? ' disabled' : ''}><i class="material-icons">arrow_upward</i></button>
              <button type="button" class="cfm-btn" data-act="down" title="${escapeHtml(t('cf.down'))}"${k === shown.length - 1 ? ' disabled' : ''}><i class="material-icons">arrow_downward</i></button>
              <button type="button" class="cfm-btn" data-act="edit" title="${escapeHtml(t('cf.edit'))}"><i class="material-icons">edit</i></button>
              <button type="button" class="cfm-btn danger" data-act="del" title="${escapeHtml(t('cf.delete'))}"><i class="material-icons">delete</i></button>
            </td></tr>`).join('')
        : `<tr><td colspan="4" class="cfm-empty">${escapeHtml(t('cf.noRules'))}</td></tr>`
    }
    draw()
    overlay.querySelector('[name=scope]').addEventListener('change', e => {
      syncRanges()
      current = e.target.value
      draw()
    })
    const close = res => {
      // закрываем как по «Отмене», но отдаём результат
      const cancel = overlay.querySelector('[data-cancel]')
      resolve(res)
      cancel.click()
    }
    overlay.addEventListener('click', e => {
      const b = e.target.closest('[data-act]')
      if (!b) return
      syncRanges()
      if (b.dataset.act === 'add') return close({list, add: true, scope: current})
      const i = +b.closest('tr').dataset.i
      // соседнее видимое правило — для перестановки в пределах показанного списка
      const visible = [...body.querySelectorAll('tr[data-i]')].map(tr => +tr.dataset.i)
      const k = visible.indexOf(i)
      if (b.dataset.act === 'up' || b.dataset.act === 'down') {
        const j = visible[b.dataset.act === 'up' ? k - 1 : k + 1]
        if (j === undefined) return
        const next = [...list];
        [next[i], next[j]] = [next[j], next[i]]
        list = next
        draw()
      } else if (b.dataset.act === 'del') {
        list = list.filter((_, x) => x !== i)
        draw()
      } else if (b.dataset.act === 'edit') {
        close({list, edit: i, scope: current})
      }
    })
  })
}

/** «Первые 10»: Promise<{top, percent, count}|null>. */
export function top10Dialog(current) {
  const cur = current || {top: true, percent: false, count: 10}
  return new Promise(resolve => {
    modal(`
      <div class="dialog__title">${escapeHtml(t('filter.top10'))}</div>
      <div class="cfilter cfilter--3">
        <select class="dialog__input" name="dir">${opt('top', t('filter.top'), cur.top ? 'top' : 'bottom')}${opt('bottom', t('filter.bottom'), cur.top ? 'top' : 'bottom')}</select>
        <input class="dialog__input" type="number" min="1" name="n" value="${cur.count}">
        <select class="dialog__input" name="unit">${opt('items', t('filter.items'), cur.percent ? 'pct' : 'items')}${opt('pct', t('filter.percent'), cur.percent ? 'pct' : 'items')}</select>
      </div>
      ${buttons()}`,
    o => {
      const n = Math.max(1, Math.floor(Number(o.querySelector('[name=n]').value) || 10))
      resolve({top: o.querySelector('[name=dir]').value === 'top', percent: o.querySelector('[name=unit]').value === 'pct', count: n})
    }, () => resolve(null), '[name=n]')
  })
}

/** Вставка спарклайнов: Promise<{data, location, color, markers, highLow}|null>. */
export function sparklineDialog({type, data, location}) {
  const value = (name, v) => `<input class="dialog__input" name="${name}" value="${escapeHtml(v)}">`
  return new Promise(resolve => {
    modal(`
      <div class="dialog__title">${escapeHtml(t('spark.title.' + type))}</div>
      <div class="dialog__grid">
        ${row(t('spark.data'), value('data', data))}
        ${row(t('spark.location'), value('location', location))}
        ${row(t('spark.color'), `<input class="dialog__input dialog__color" type="color" name="color" value="${type === 'line' ? '#376092' : '#4472C4'}">`)}
        ${type === 'line' ? `<label class="dialog__check"><input type="checkbox" name="markers"> ${escapeHtml(t('spark.markers'))}</label>` : ''}
        ${type !== 'winloss' ? `<label class="dialog__check"><input type="checkbox" name="highLow"> ${escapeHtml(t('spark.highLow'))}</label>` : ''}
        <div class="dialog__hint">${escapeHtml(t('spark.hint'))}</div>
      </div>
      ${buttons()}`,
    o => resolve({
      data: o.querySelector('[name=data]').value,
      location: o.querySelector('[name=location]').value,
      color: o.querySelector('[name=color]').value.toUpperCase(),
      markers: !!o.querySelector('[name=markers]')?.checked,
      highLow: !!o.querySelector('[name=highLow]')?.checked
    }), () => resolve(null), '[name=data]', 'dialog--wide')
  })
}

// ---------------- сводная таблица ----------------

export const PIVOT_AGGS = ['sum', 'count', 'average', 'max', 'min']
export const PIVOT_SHOWS = ['', 'total', 'col', 'row']
const DATE_UNITS = ['years', 'quarters', 'months']

/**
 * Поля сводной: Promise<{source, dest, at, rows, cols, values, filters, groups}|null>.
 * fields — заголовки источника; dateFields — номера полей с датами (для них в списках
 * есть группы «Годы/Кварталы/Месяцы (поле)»); valuesOf(key) — уникальные значения
 * поля для фильтра (key — номер поля или «gПоле:единица»).
 */
export function pivotDialog({fields, dateFields = [], source, def, valuesOf, edit}) {
  const n = fields.length
  const cur = def || {rows: [0], cols: [], values: [{field: Math.max(0, n - 1), agg: 'sum'}]}
  // поле -> ключ списка: исходное — номер, группа дат — «gПоле:единица»
  const keyOf = ext => {
    if (ext === undefined) return ''
    if (ext < n) return String(ext)
    const g = (cur.groups || [])[ext - n]
    return g ? `g${g.field}:${g.by}` : ''
  }
  const options = [
    ...fields.map((f, i) => ({key: String(i), label: f})),
    ...dateFields.flatMap(i => DATE_UNITS.map(by => ({key: `g${i}:${by}`, label: t('pivot.unit.' + by, {field: fields[i]})})))
  ]
  const fieldSel = (name, value, allowNone, list = options) => `<select class="dialog__input" name="${name}">` +
    (allowNone ? opt('', t('pivot.none'), value) : '') +
    list.map(o => opt(o.key, o.label, value)).join('') + '</select>'
  const srcOnly = options.slice(0, n)
  const aggSel = (name, value) => `<select class="dialog__input" name="${name}">${PIVOT_AGGS.map(a => opt(a, t('pivot.agg.' + a, {field: ''}).trim(), value)).join('')}</select>`
  const showSel = (name, value) => `<select class="dialog__input" name="${name}">${PIVOT_SHOWS.map(a => opt(a, t('pivot.show.' + (a || 'none')), value)).join('')}</select>`
  const filter = (cur.filters || [])[0]
  return new Promise(resolve => {
    const overlay = modal(`
      <div class="dialog__title">${escapeHtml(t(edit ? 'pivot.editTitle' : 'pivot.title'))}</div>
      <div class="dialog__grid">
        ${row(t('pivot.source'), `<input class="dialog__input" name="source" value="${escapeHtml(source)}"${edit ? ' readonly' : ''}>`)}
        ${edit ? '' : row(t('pivot.dest'), `<select class="dialog__input" name="dest">${opt('new', t('pivot.newSheet'), 'new')}${opt('here', t('pivot.thisSheet'), 'new')}</select>`)}
        ${edit ? '' : row(t('pivot.at'), `<input class="dialog__input" name="at" placeholder="H2" disabled>`)}
        <div class="dialog__sep">${escapeHtml(t('pivot.rows'))}</div>
        <div class="pv-grid">${[0, 1, 2].map(i => fieldSel('row' + i, keyOf(cur.rows[i]), true)).join('')}</div>
        <div class="dialog__sep">${escapeHtml(t('pivot.cols'))}</div>
        <div class="pv-grid">${[0, 1, 2].map(i => fieldSel('col' + i, keyOf(cur.cols[i]), true)).join('')}</div>
        <div class="dialog__sep">${escapeHtml(t('pivot.values'))}</div>
        ${[0, 1, 2].map(i => `<div class="pv-grid">${fieldSel('vf' + i, cur.values[i] ? String(cur.values[i].field) : '', i > 0, srcOnly)}${aggSel('va' + i, cur.values[i]?.agg || 'sum')}${showSel('vs' + i, cur.values[i]?.show || '')}</div>`).join('')}
        <div class="dialog__sep">${escapeHtml(t('pivot.filter'))}</div>
        <div class="pv-grid pv-grid--2">${fieldSel('ff', keyOf(filter?.field), true)}<select class="dialog__input pv-multi" name="fv" multiple size="4"></select></div>
        <div class="dialog__hint">${escapeHtml(t('pivot.filterAll'))} ${escapeHtml(t('pivot.hint'))}</div>
      </div>
      ${buttons()}`,
    o => {
      const get = k => o.querySelector(`[name=${k}]`)?.value ?? ''
      // группы дат — в порядке первого использования; ключи -> номера полей
      const groups = []
      const extOf = key => {
        if (!key.startsWith('g')) return Number(key)
        const [f, by] = key.slice(1).split(':')
        let k = groups.findIndex(g => g.field === Number(f) && g.by === by)
        if (k < 0) k = groups.push({field: Number(f), by}) - 1
        return n + k
      }
      const pick = list => list.filter(v => v !== '').filter((v, i, a) => a.indexOf(v) === i)
      const rowKeys = pick([0, 1, 2].map(i => get('row' + i)))
      const colKeys = pick([0, 1, 2].map(i => get('col' + i))).filter(k => !rowKeys.includes(k))
      const rows = rowKeys.map(extOf)
      const cols = colKeys.map(extOf)
      const values = [0, 1, 2].map(i => ({f: get('vf' + i), agg: get('va' + i), show: get('vs' + i)})).filter(v => v.f !== '')
        .map(v => ({field: Number(v.f), agg: v.agg, ...(v.show ? {show: v.show} : {})}))
      if (!values.length) return resolve(null)
      const ff = get('ff')
      const picked = [...o.querySelectorAll('[name=fv] option')].filter(x => x.selected).map(x => x.value)
      const filters = ff !== '' ? [{field: extOf(ff), values: picked}] : []
      resolve({source: get('source'), dest: get('dest') || 'here', at: get('at'), rows, cols, values, filters, groups})
    }, () => resolve(null), 'select', 'dialog--wide')
    const dest = overlay.querySelector('[name=dest]')
    const at = overlay.querySelector('[name=at]')
    if (dest) dest.addEventListener('change', () => (at.disabled = dest.value === 'new'))
    const ffSel = overlay.querySelector('[name=ff]')
    const fv = overlay.querySelector('[name=fv]')
    const fill = keep => {
      const f = ffSel.value
      const list = f === '' ? [] : valuesOf(f)
      fv.innerHTML = list.map(v => `<option value="${escapeHtml(v)}"${keep && keep.includes(v) ? ' selected' : ''}>${escapeHtml(v || t('pivot.blank'))}</option>`).join('')
      fv.disabled = f === ''
    }
    fill(filter ? filter.values : null)
    ffSel.addEventListener('change', () => fill(null))
  })
}
