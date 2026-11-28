// Выпадающее окно автофильтра (как в Excel): сортировка, снятие фильтра,
// фильтр по цвету, числовые/текстовые фильтры, поиск и список значений столбца
// с галочками; для дат — дерево «год → месяц → день».

import {escapeHtml} from '@core/utils'
import {t} from '@/i18n'

let current = null

export function closeFilterPopup() {
  if (current) {
    current.remove()
    current = null
  }
}

const MONTHS = n => t('filter.month.' + n)

/**
 * @param anchor элемент-кнопка фильтра
 * @param opts {
 *   title, values: [{text, count, num, date?: {y, m, d}}], allowed: Set|null, active,
 *   kind: text|number|date, ops: [op], custom: bool,
 *   colors: {fill: [css], font: [css]}, color: {kind, color}|null,
 *   onSort(asc), onApply(list|null, dates?), onCustom(op), onColor({kind, color})
 * }
 */
export function openFilterPopup(anchor, opts) {
  closeFilterPopup()
  const {values, allowed} = opts
  const checked = new Set(values.filter(v => !allowed || allowed.has(v.text)).map(v => v.text))
  const el = document.createElement('div')
  el.className = 'filter-pop'
  const label = v => (v.text === '' ? `(${t('filter.blanks')})` : v.text)
  const isDate = opts.kind === 'date'
  const colors = opts.colors || {fill: [], font: []}
  const hasColors = colors.fill.length > 1 || colors.font.length > 1
  const swatch = (kind, c) => {
    const on = opts.color && opts.color.kind === kind && opts.color.color.toUpperCase() === c.toUpperCase()
    const css = kind === 'fill'
      ? (c === 'none' ? 'background:#fff' : `background:${c}`)
      : `color:${c}`
    return `<button type="button" class="filter-pop__swatch${on ? ' on' : ''}" data-color="${kind}:${c}" style="${css}" ` +
      `title="${escapeHtml(c === 'none' ? t('filter.noFill') : c)}">${kind === 'font' ? 'A' : c === 'none' ? '∅' : ''}</button>`
  }
  const tree = isDate ? dateTree(values) : null
  el.innerHTML = `
    <button type="button" class="filter-pop__cmd" data-sort="asc"><i class="material-icons">arrow_upward</i>${escapeHtml(t('menu.sortAsc'))}</button>
    <button type="button" class="filter-pop__cmd" data-sort="desc"><i class="material-icons">arrow_downward</i>${escapeHtml(t('menu.sortDesc'))}</button>
    <button type="button" class="filter-pop__cmd" data-clear${opts.active ? '' : ' disabled'}><i class="material-icons">filter_alt_off</i>${escapeHtml(t('filter.clearCol', {name: opts.title}))}</button>
    ${hasColors ? `<button type="button" class="filter-pop__cmd filter-pop__more" data-toggle="colors"><i class="material-icons">${opts.color ? 'check' : 'palette'}</i>${escapeHtml(t('filter.byColor'))}<i class="material-icons filter-pop__chev">chevron_right</i></button>
    <div class="filter-pop__ops" data-panel="colors" hidden>
      ${colors.fill.length > 1 ? `<div class="filter-pop__cap">${escapeHtml(t('filter.byFill'))}</div><div class="filter-pop__swatches">${colors.fill.map(c => swatch('fill', c)).join('')}</div>` : ''}
      ${colors.font.length > 1 ? `<div class="filter-pop__cap">${escapeHtml(t('filter.byFont'))}</div><div class="filter-pop__swatches">${colors.font.map(c => swatch('font', c)).join('')}</div>` : ''}
    </div>` : ''}
    <button type="button" class="filter-pop__cmd filter-pop__more" data-toggle="ops"><i class="material-icons">${opts.custom ? 'check' : 'tune'}</i>${escapeHtml(t('filter.kind.' + (opts.kind || 'text')))}<i class="material-icons filter-pop__chev">chevron_right</i></button>
    <div class="filter-pop__ops" data-panel="ops" hidden>
      ${(opts.ops || []).map(op => `<button type="button" class="filter-pop__op" data-op="${op}">${escapeHtml(t('filter.op.' + op))}${['aboveAverage', 'belowAverage'].includes(op) ? '' : '…'}</button>`).join('')}
      <button type="button" class="filter-pop__op" data-op="">${escapeHtml(t('filter.customItem'))}…</button>
    </div>
    <input class="filter-pop__search" type="search" placeholder="${escapeHtml(t('filter.search'))}">
    <div class="filter-pop__list">
      <label class="filter-pop__item filter-pop__all"><input type="checkbox" data-all> ${escapeHtml(t('filter.selectAll'))}</label>
      ${tree ? treeHtml(tree, values, checked, label) : values.map((v, i) => itemHtml(v, i, checked, label)).join('')}
    </div>
    <div class="filter-pop__buttons">
      <button type="button" class="dialog__btn" data-cancel>${escapeHtml(t('dialog.cancel'))}</button>
      <button type="button" class="dialog__btn dialog__btn--primary" data-ok>${escapeHtml(t('dialog.ok'))}</button>
    </div>`
  document.body.append(el)
  const r = anchor.getBoundingClientRect()
  const w = el.offsetWidth
  el.style.left = Math.max(4, Math.min(r.right - w, window.innerWidth - w - 4)) + 'px'
  el.style.top = Math.max(4, Math.min(r.bottom + 2, window.innerHeight - el.offsetHeight - 4)) + 'px'

  const boxes = [...el.querySelectorAll('[data-v]')]
  const all = el.querySelector('[data-all]')
  // свёрнутые группы дерева не мешают «Выделить всё»; скрывает только поиск
  const visibleBox = b => !b.closest('.filter-pop__item').hidden && !b.closest('.filter-pop__group[hidden]')
  /** Состояние узлов дерева (год/месяц) по их дням. */
  const syncTree = () => {
    for (const node of [...el.querySelectorAll('[data-node]')].reverse()) {
      const kids = [...node.parentElement.querySelectorAll(':scope > .filter-pop__kids [data-v]')]
      const on = kids.filter(b => b.checked).length
      const box = node.querySelector('input')
      box.checked = on === kids.length && on > 0
      box.indeterminate = on > 0 && on < kids.length
    }
  }
  const syncAll = () => {
    if (tree) syncTree()
    const visible = boxes.filter(visibleBox)
    const on = visible.filter(b => b.checked).length
    all.checked = on === visible.length && on > 0
    all.indeterminate = on > 0 && on < visible.length
    el.querySelector('[data-ok]').disabled = !boxes.some(b => b.checked)
  }
  syncAll()
  all.addEventListener('change', () => {
    boxes.forEach(b => {
      if (visibleBox(b)) b.checked = all.checked
    })
    syncAll()
  })
  el.querySelector('.filter-pop__list').addEventListener('change', e => {
    const node = e.target.closest('[data-node]')
    if (node && e.target.matches('input')) {
      // галочка года/месяца — на все его дни
      node.parentElement.querySelectorAll(':scope > .filter-pop__kids [data-v]').forEach(b => (b.checked = e.target.checked))
    }
    syncAll()
  })
  el.querySelector('.filter-pop__list').addEventListener('click', e => {
    const tw = e.target.closest('[data-twist]')
    if (!tw) return
    e.preventDefault()
    const group = tw.closest('.filter-pop__group')
    group.classList.toggle('open')
    tw.textContent = group.classList.contains('open') ? 'expand_more' : 'chevron_right'
  })
  const search = el.querySelector('.filter-pop__search')
  search.addEventListener('input', () => {
    const q = search.value.trim().toLowerCase()
    boxes.forEach(b => {
      const v = values[+b.dataset.v]
      const hit = !q || label(v).toLowerCase().includes(q)
      b.closest('.filter-pop__item').hidden = !hit
      // как в Excel: при поиске отмечены только найденные
      if (q) b.checked = hit
    })
    if (tree) {
      // группы без найденных дней прячем, с найденными — раскрываем
      for (const g of [...el.querySelectorAll('.filter-pop__group')].reverse()) {
        const any = [...g.querySelectorAll('[data-v]')].some(b => !b.closest('.filter-pop__item').hidden)
        g.hidden = !any
        g.classList.toggle('open', !!q && any)
      }
    }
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
    const toggle = e.target.closest('[data-toggle]')
    if (toggle) {
      const panel = el.querySelector(`[data-panel="${toggle.dataset.toggle}"]`)
      panel.hidden = !panel.hidden
      return
    }
    const sw = e.target.closest('[data-color]')
    if (sw) {
      const [kind, ...rest] = sw.dataset.color.split(':')
      return finish(() => opts.onColor({kind, color: rest.join(':')}))
    }
    const op = e.target.closest('[data-op]')
    if (op) return finish(() => opts.onCustom(op.dataset.op))
    if (e.target.closest('[data-cancel]')) return finish()
    if (e.target.closest('[data-ok]')) {
      if (tree) {
        const {list, dates, everything} = collectTree(tree, values, boxes)
        return finish(() => opts.onApply(everything ? null : list, dates))
      }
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

function itemHtml(v, i, checked, label) {
  return `<label class="filter-pop__item" data-i="${i}"><input type="checkbox" data-v="${i}"${checked.has(v.text) ? ' checked' : ''}> ` +
    `<span>${escapeHtml(label(v))}</span><em>${v.count}</em></label>`
}

/** Дерево дат: год -> месяц -> индексы значений; остальные значения (пустые, текст) — отдельно. */
function dateTree(values) {
  const years = new Map()
  const rest = []
  values.forEach((v, i) => {
    if (!v.date) return rest.push(i)
    const {y, m} = v.date
    if (!years.has(y)) years.set(y, new Map())
    const months = years.get(y)
    if (!months.has(m)) months.set(m, [])
    months.get(m).push(i)
  })
  return {years: [...years.entries()].sort((a, b) => a[0] - b[0]), rest}
}

function treeHtml(tree, values, checked, label) {
  let out = ''
  for (const [y, months] of tree.years) {
    out += `<div class="filter-pop__group"><label class="filter-pop__node" data-node="y"><i class="material-icons" data-twist>chevron_right</i><input type="checkbox"> ${y}</label><div class="filter-pop__kids">`
    for (const [m, idx] of [...months.entries()].sort((a, b) => a[0] - b[0])) {
      out += `<div class="filter-pop__group"><label class="filter-pop__node" data-node="m"><i class="material-icons" data-twist>chevron_right</i><input type="checkbox"> ${escapeHtml(MONTHS(m))}</label><div class="filter-pop__kids">`
      out += idx.sort((a, b) => values[a].date.d - values[b].date.d)
          .map(i => `<label class="filter-pop__item" data-i="${i}"><input type="checkbox" data-v="${i}"${checked.has(values[i].text) ? ' checked' : ''}> <span>${values[i].date.d}</span><em>${values[i].count}</em></label>`).join('')
      out += '</div></div>'
    }
    out += '</div></div>'
  }
  return out + tree.rest.map(i => itemHtml(values[i], i, checked, label)).join('')
}

/** Отмеченное в дереве -> группы дат (целый год/месяц сворачиваются) + прочие значения. */
function collectTree(tree, values, boxes) {
  const on = i => boxes.find(b => +b.dataset.v === i).checked
  const dates = []
  let everything = true
  for (const [y, months] of tree.years) {
    const all = [...months.values()].flat()
    if (all.every(on)) {
      dates.push({y})
      continue
    }
    everything = false
    for (const [m, idx] of months) {
      if (idx.every(on)) dates.push({y, m})
      else idx.filter(on).forEach(i => dates.push({y, m, d: values[i].date.d}))
    }
  }
  const list = tree.rest.filter(i => on(i)).map(i => values[i].text)
  if (list.length !== tree.rest.length) everything = false
  return {list, dates, everything}
}
