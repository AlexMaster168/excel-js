// Лёгкое контекстное/выпадающее меню. Рисует div в body, сам закрывается по клику
// вне, Escape или выбору пункта.
// items: [{label, onClick, danger?, icon?, hint?} | {divider: true}]
// label — уже экранированный текст (может содержать HTML).

import {escapeHtml} from '@core/utils'

let activeMenu = null
let cleanup = null

export function closeContextMenu() {
  if (activeMenu) {
    activeMenu.remove()
    activeMenu = null
  }
  if (cleanup) {
    cleanup()
    cleanup = null
  }
}

export function showContextMenu(x, y, items) {
  closeContextMenu()
  // подряд идущие и крайние разделители убираем
  const list = items.filter((it, i, arr) => !(it.divider && (i === 0 || i === arr.length - 1 || arr[i - 1].divider)))

  const el = document.createElement('div')
  el.className = 'context-menu'
  el.innerHTML = list
      .map((it, i) =>
        it.divider
          ? '<div class="context-menu__divider"></div>'
          : `<div class="context-menu__item${it.danger ? ' danger' : ''}" data-idx="${i}">
               <i class="material-icons context-menu__icon">${it.icon || ''}</i>
               <span class="context-menu__label">${it.label}</span>
               <span class="context-menu__hint">${escapeHtml(it.hint || '')}</span>
             </div>`)
      .join('')

  el.addEventListener('mousedown', e => {
    e.stopPropagation()
    e.preventDefault()
  })
  el.addEventListener('click', e => {
    const node = e.target.closest('[data-idx]')
    if (!node) return
    const item = list[+node.dataset.idx]
    closeContextMenu()
    if (item && typeof item.onClick === 'function') item.onClick()
  })

  document.body.appendChild(el)
  let left = x
  let top = y
  const rect = el.getBoundingClientRect()
  if (left + rect.width > window.innerWidth) left = Math.max(4, window.innerWidth - rect.width - 4)
  if (top + rect.height > window.innerHeight) top = Math.max(4, window.innerHeight - rect.height - 4)
  el.style.left = left + 'px'
  el.style.top = top + 'px'

  const onDocMousedown = ev => {
    if (!el.contains(ev.target)) closeContextMenu()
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
  activeMenu = el
}
