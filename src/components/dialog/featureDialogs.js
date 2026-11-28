// Диалоги функций Excel: примечание, проверка данных, правило условного
// форматирования, имена (определить / диспетчер имён).

import {escapeHtml} from '@core/utils'
import {modal} from '@/components/dialog/promptDialog'
import {t} from '@/i18n'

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

function presetSelect(name = 'preset') {
  return `<select class="dialog__input" name="${name}">` +
    CF_PRESETS.map((p, i) => {
      const css = Object.entries(p.style).map(([k, v]) =>
        `${k.replace(/[A-Z]/g, m => '-' + m.toLowerCase())}:${v}`).join(';')
      return `<option value="${i}" style="${escapeHtml(css)}">${escapeHtml(t('cf.preset.' + p.key))}</option>`
    }).join('') + '</select>'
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
  let body
  switch (kind) {
    case 'between':
      body = row(t('cf.from'), value('a', defaults.a)) + row(t('cf.to'), value('b', defaults.b))
      break
    case 'duplicate':
      body = row(t('cf.values'), `<select class="dialog__input" name="mode">${opt('dup', t('cf.duplicate'), 'dup')}${opt('uniq', t('cf.unique'), '')}</select>`)
      break
    case 'top':
    case 'bottom':
    case 'topPct':
    case 'bottomPct':
      body = row(t(kind.endsWith('Pct') ? 'cf.percent' : 'cf.count'), `<input class="dialog__input" type="number" min="1" name="a" value="10">`)
      break
    case 'formula':
      body = row(t('cf.formula'), value('a', '=')) + `<div class="dialog__hint">${escapeHtml(t('cf.formulaHint'))}</div>`
      break
    default:
      body = row(t(kind === 'text' ? 'cf.text' : 'cf.value'), value('a', defaults.a))
  }
  return new Promise(resolve => {
    modal(`
      <div class="dialog__title">${escapeHtml(t('cf.k.' + kind))}</div>
      <div class="dialog__grid">
        ${body}
        ${row(t('cf.style'), presetSelect())}
      </div>
      ${buttons()}`,
    o => {
      const get = n => o.querySelector(`[name=${n}]`)?.value.trim() ?? ''
      const style = {...CF_PRESETS[+get('preset')]?.style}
      const a = get('a')
      switch (kind) {
        case 'greaterThan':
        case 'lessThan':
        case 'equal':
          return resolve(a === '' ? null : {type: 'cellIs', operator: kind, formula1: a, style})
        case 'between':
          return resolve(a === '' ? null : {type: 'cellIs', operator: 'between', formula1: a, formula2: get('b') || a, style})
        case 'text':
          return resolve(a === '' ? null : {type: 'containsText', operator: 'containsText', text: a, style})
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
          return resolve(null)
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
