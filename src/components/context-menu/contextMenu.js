// Лёгкое контекстное/выпадающее меню. Рисует div в body, сам закрывается по клику
// вне, Escape или выбору пункта. Пункт с items открывает подменю справа (по наведению).
// items: [{label, onClick, danger?, icon?, hint?, items?, checked?} | {divider: true} | {header: '...'}]
// label — уже экранированный текст (может содержать HTML).

import {escapeHtml} from '@core/utils'

let menus = []
let cleanup = null

export function closeContextMenu() {
  for (const m of menus) m.remove()
  menus = []
  if (cleanup) {
    cleanup()
    cleanup = null
  }
}

function closeFrom(level) {
  while (menus.length > level) menus.pop().remove()
}

function build(items, level) {
  // подряд идущие и крайние разделители убираем
  const list = items.filter((it, i, arr) => !(it.divider && (i === 0 || i === arr.length - 1 || arr[i - 1].divider)))
  const el = document.createElement('div')
  el.className = 'context-menu'
  el.innerHTML = list
      .map((it, i) => {
        if (it.divider) return '<div class="context-menu__divider"></div>'
        if (it.header) return `<div class="context-menu__header">${escapeHtml(it.header)}</div>`
        const sub = it.items ? ' has-sub' : ''
        const icon = it.checked ? 'check' : it.icon || ''
        return `<div class="context-menu__item${it.danger ? ' danger' : ''}${sub}" data-idx="${i}">
               <i class="material-icons context-menu__icon">${icon}</i>
               <span class="context-menu__label">${it.label}</span>
               <span class="context-menu__hint">${it.items ? '<i class="material-icons">chevron_right</i>' : escapeHtml(it.hint || '')}</span>
             </div>`
      })
      .join('')

  el.addEventListener('mousedown', e => {
    e.stopPropagation()
    e.preventDefault()
  })
  el.addEventListener('click', e => {
    const node = e.target.closest('[data-idx]')
    if (!node) return
    const item = list[+node.dataset.idx]
    if (item && item.items) {
      openSub(node, item.items, level)
      return
    }
    closeContextMenu()
    if (item && typeof item.onClick === 'function') item.onClick()
  })
  let hoverTimer = 0
  el.addEventListener('mouseover', e => {
    const node = e.target.closest('[data-idx]')
    if (!node) return
    clearTimeout(hoverTimer)
    const item = list[+node.dataset.idx]
    hoverTimer = setTimeout(() => {
      if (item && item.items) openSub(node, item.items, level)
      else closeFrom(level + 1)
    }, 120)
  })
  return el
}

function place(el, x, y, altX) {
  document.body.appendChild(el)
  let left = x
  let top = y
  const rect = el.getBoundingClientRect()
  if (left + rect.width > window.innerWidth) {
    left = altX !== undefined ? Math.max(4, altX - rect.width) : Math.max(4, window.innerWidth - rect.width - 4)
  }
  if (top + rect.height > window.innerHeight) top = Math.max(4, window.innerHeight - rect.height - 4)
  el.style.left = left + 'px'
  el.style.top = top + 'px'
}

function openSub(node, items, level) {
  closeFrom(level + 1)
  const r = node.getBoundingClientRect()
  const el = build(items, level + 1)
  place(el, r.right - 2, r.top - 4, r.left + 2)
  menus.push(el)
  node.parentElement.querySelectorAll('.context-menu__item.open').forEach(n => n.classList.remove('open'))
  node.classList.add('open')
}

export function showContextMenu(x, y, items) {
  closeContextMenu()
  const el = build(items, 0)
  place(el, x, y)
  menus.push(el)

  const onDocMousedown = ev => {
    if (!menus.some(m => m.contains(ev.target))) closeContextMenu()
  }
  const onKey = ev => {
    if (ev.key === 'Escape') closeContextMenu()
  }
  setTimeout(() => {
    document.addEventListener('mousedown', onDocMousedown)
    document.addEventListener('keydown', onKey)
  }, 0)
  cleanup = () => {
    document.removeEventListener('mousedown', onDocMousedown)
    document.removeEventListener('keydown', onKey)
  }
}
