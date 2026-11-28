// «Найти и заменить» (Ctrl+F / Ctrl+H): немодальная панель поверх листа.
// Ищет по показанным значениям или по формулам, с учётом регистра и «ячейка целиком».

import {escapeHtml} from '@core/utils'
import {t} from '@/i18n'
import {toast} from '@/components/dialog/toast'

let current = null

function parseId(id) {
  const i = id.indexOf(':')
  return [+id.slice(0, i), +id.slice(i + 1)]
}

export function openFindDialog(api) {
  if (current) current.remove()
  const el = document.createElement('div')
  el.className = 'find-dialog'
  el.innerHTML = `
    <div class="find-dialog__head">
      <span>${escapeHtml(t('find.title'))}</span>
      <button class="find-dialog__close" data-act="close">&times;</button>
    </div>
    <label class="find-dialog__row">${escapeHtml(t('find.what'))}<input data-f="what" /></label>
    <label class="find-dialog__row find-replace">${escapeHtml(t('find.with'))}<input data-f="with" /></label>
    <div class="find-dialog__opts">
      <label><input type="checkbox" data-f="case" /> ${escapeHtml(t('find.matchCase'))}</label>
      <label><input type="checkbox" data-f="whole" /> ${escapeHtml(t('find.whole'))}</label>
      <label><input type="checkbox" data-f="formulas" /> ${escapeHtml(t('find.inFormulas'))}</label>
    </div>
    <div class="find-dialog__buttons">
      <button class="dialog__btn find-replace" data-act="replaceAll">${escapeHtml(t('find.replaceAll'))}</button>
      <button class="dialog__btn find-replace" data-act="replace">${escapeHtml(t('find.replace'))}</button>
      <button class="dialog__btn dialog__btn--primary" data-act="next">${escapeHtml(t('find.next'))}</button>
    </div>
    <div class="find-dialog__status"></div>
  `
  el.classList.toggle('with-replace', !!api.replace)
  const $ = sel => el.querySelector(sel)
  const status = $('.find-dialog__status')
  const opts = () => ({
    what: $('[data-f=what]').value,
    with: $('[data-f=with]').value,
    matchCase: $('[data-f=case]').checked,
    whole: $('[data-f=whole]').checked,
    formulas: $('[data-f=formulas]').checked
  })

  const matcher = o => {
    const esc = o.what.replace(/[.*+?^${}()|[\]\\]/g, '\\$&').replace(/\\\*/g, '.*').replace(/\\\?/g, '.')
    return new RegExp(o.whole ? `^${esc}$` : esc, o.matchCase ? 'g' : 'gi')
  }

  const textOf = (sheet, id, o) => {
    if (o.formulas) return sheet.dataState[id] ?? ''
    const [r, c] = parseId(id)
    return api.display().cell(api.sheetIndex(), r, c).text
  }

  /** Все совпадения в порядке «по строкам». */
  const matches = o => {
    if (!o.what) return []
    const sheet = api.sheet()
    const re = matcher(o)
    return Object.keys(sheet.dataState)
        .filter(id => {
          re.lastIndex = 0
          return re.test(textOf(sheet, id, o))
        })
        .map(parseId)
        .sort((a, b) => a[0] - b[0] || a[1] - b[1])
  }

  const next = () => {
    const o = opts()
    const list = matches(o)
    if (!list.length) {
      status.textContent = t('find.none')
      return null
    }
    const [r0, c0] = api.start()
    const hit = list.find(([r, c]) => r > r0 || (r === r0 && c > c0)) || list[0]
    api.select(hit[0], hit[1])
    status.textContent = t('find.count', {n: list.length})
    return hit
  }

  const replaceIn = (raw, o) => {
    const re = matcher(o)
    return raw.replace(re, o.with)
  }

  el.addEventListener('click', e => {
    const act = e.target.closest('[data-act]')?.dataset.act
    if (!act) return
    const o = opts()
    if (act === 'close') {
      close()
    } else if (act === 'next') {
      next()
    } else if (act === 'replace') {
      const [r, c] = api.start()
      const sheet = api.sheet()
      const id = `${r}:${c}`
      const raw = sheet.dataState[id]
      const re = matcher(o)
      if (raw !== undefined && re.test(o.formulas ? raw : textOf(sheet, id, o))) {
        api.apply({[id]: replaceIn(raw, o)})
      }
      next()
    } else if (act === 'replaceAll') {
      const sheet = api.sheet()
      const cells = {}
      for (const [r, c] of matches({...o, formulas: true})) {
        const id = `${r}:${c}`
        cells[id] = replaceIn(sheet.dataState[id], o)
      }
      const n = Object.keys(cells).length
      if (n) api.apply(cells)
      status.textContent = t('find.replaced', {n})
      toast(t('find.replaced', {n}), n ? 'success' : 'info', 3000)
    }
  })
  el.addEventListener('keydown', e => {
    e.stopPropagation()
    if (e.key === 'Enter') {
      e.preventDefault()
      next()
    } else if (e.key === 'Escape') {
      close()
    }
  })
  el.addEventListener('mousedown', e => e.stopPropagation())

  function close() {
    el.remove()
    current = null
    api.done()
  }

  document.body.append(el)
  current = el
  const what = $('[data-f=what]')
  what.focus()
}
