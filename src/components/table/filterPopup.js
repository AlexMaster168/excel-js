// Выпадающее окно автофильтра (как в Excel): сортировка, снятие фильтра,
// поиск и список значений столбца с галочками.

import {escapeHtml} from '@core/utils'
import {t} from '@/i18n'

let current = null

export function closeFilterPopup() {
  if (current) {
    current.remove()
    current = null
  }
}

/**
 * @param anchor элемент-кнопка фильтра
 * @param opts {title, values: [{text, count}], allowed: Set|null, active, kind: text|number|date,
 *   ops: [op], custom: bool, onSort(asc), onApply(list|null), onCustom(op)}
 */
export function openFilterPopup(anchor, opts) {
  closeFilterPopup()
  const {values, allowed} = opts
  const checked = new Set(values.filter(v => !allowed || allowed.has(v.text)).map(v => v.text))
  const el = document.createElement('div')
  el.className = 'filter-pop'
  const label = v => (v.text === '' ? `(${t('filter.blanks')})` : v.text)
  el.innerHTML = `
    <button type="button" class="filter-pop__cmd" data-sort="asc"><i class="material-icons">arrow_upward</i>${escapeHtml(t('menu.sortAsc'))}</button>
    <button type="button" class="filter-pop__cmd" data-sort="desc"><i class="material-icons">arrow_downward</i>${escapeHtml(t('menu.sortDesc'))}</button>
    <button type="button" class="filter-pop__cmd" data-clear${opts.active ? '' : ' disabled'}><i class="material-icons">filter_alt_off</i>${escapeHtml(t('filter.clearCol', {name: opts.title}))}</button>
    <button type="button" class="filter-pop__cmd filter-pop__more" data-more><i class="material-icons">${opts.custom ? 'check' : 'tune'}</i>${escapeHtml(t('filter.kind.' + (opts.kind || 'text')))}<i class="material-icons filter-pop__chev">chevron_right</i></button>
    <div class="filter-pop__ops" hidden>
      ${(opts.ops || []).map(op => `<button type="button" class="filter-pop__op" data-op="${op}">${escapeHtml(t('filter.op.' + op))}…</button>`).join('')}
      <button type="button" class="filter-pop__op" data-op="">${escapeHtml(t('filter.customItem'))}…</button>
    </div>
    <input class="filter-pop__search" type="search" placeholder="${escapeHtml(t('filter.search'))}">
    <div class="filter-pop__list">
      <label class="filter-pop__item filter-pop__all"><input type="checkbox" data-all> ${escapeHtml(t('filter.selectAll'))}</label>
      ${values.map((v, i) => `<label class="filter-pop__item" data-i="${i}"><input type="checkbox" data-v="${i}"${checked.has(v.text) ? ' checked' : ''}> <span>${escapeHtml(label(v))}</span><em>${v.count}</em></label>`).join('')}
    </div>
    <div class="filter-pop__buttons">
      <button type="button" class="dialog__btn" data-cancel>${escapeHtml(t('dialog.cancel'))}</button>
      <button type="button" class="dialog__btn dialog__btn--primary" data-ok>${escapeHtml(t('dialog.ok'))}</button>
    </div>`
  document.body.append(el)
  const r = anchor.getBoundingClientRect()
  const w = el.offsetWidth
  el.style.left = Math.max(4, Math.min(r.right - w, window.innerWidth - w - 4)) + 'px'
  el.style.top = Math.min(r.bottom + 2, window.innerHeight - el.offsetHeight - 4) + 'px'

  const boxes = [...el.querySelectorAll('[data-v]')]
  const all = el.querySelector('[data-all]')
  const syncAll = () => {
    const visible = boxes.filter(b => !b.closest('label').hidden)
    const on = visible.filter(b => b.checked).length
    all.checked = on === visible.length && on > 0
    all.indeterminate = on > 0 && on < visible.length
    el.querySelector('[data-ok]').disabled = !boxes.some(b => b.checked)
  }
  syncAll()
  all.addEventListener('change', () => {
    boxes.forEach(b => {
      if (!b.closest('label').hidden) b.checked = all.checked
    })
    syncAll()
  })
  el.querySelector('.filter-pop__list').addEventListener('change', e => {
    if (e.target.dataset.v !== undefined) syncAll()
  })
  const search = el.querySelector('.filter-pop__search')
  search.addEventListener('input', () => {
    const q = search.value.trim().toLowerCase()
    boxes.forEach((b, i) => {
      const hit = !q || label(values[i]).toLowerCase().includes(q)
      b.closest('label').hidden = !hit
      // как в Excel: при поиске отмечены только найденные
      if (q) b.checked = hit
    })
    syncAll()
  })
  const finish = fn => {
    closeFilterPopup()
    document.removeEventListener('mousedown', onDoc, true)
    document.removeEventListener('keydown', onKey, true)
    if (fn) fn()
  }
  el.addEventListener('click', e => {
    const sort = e.target.closest('[data-sort]')
    if (sort) return finish(() => opts.onSort(sort.dataset.sort === 'asc'))
    if (e.target.closest('[data-clear]')) return finish(() => opts.onApply(null))
    if (e.target.closest('[data-more]')) {
      const ops = el.querySelector('.filter-pop__ops')
      ops.hidden = !ops.hidden
      return
    }
    const op = e.target.closest('[data-op]')
    if (op) return finish(() => opts.onCustom(op.dataset.op))
    if (e.target.closest('[data-cancel]')) return finish()
    if (e.target.closest('[data-ok]')) {
      const list = values.filter((_, i) => boxes[i].checked).map(v => v.text)
      return finish(() => opts.onApply(list.length === values.length ? null : list))
    }
  })
  const onDoc = e => {
    if (!el.contains(e.target) && e.target !== anchor && !anchor.contains(e.target)) finish()
  }
  const onKey = e => {
    if (e.key === 'Escape') {
      e.stopPropagation()
      finish()
    } else if (e.key === 'Enter' && el.contains(document.activeElement)) {
      e.preventDefault()
      el.querySelector('[data-ok]').click()
    }
  }
  document.addEventListener('mousedown', onDoc, true)
  document.addEventListener('keydown', onKey, true)
  current = el
  search.focus()
}
