// Уведомления в углу экрана (вместо alert) и индикатор долгой операции.

import {escapeHtml} from '@core/utils'

function host() {
  let el = document.querySelector('.toasts')
  if (!el) {
    el = document.createElement('div')
    el.className = 'toasts'
    document.body.append(el)
  }
  return el
}

/** type: info | success | warning | error. lines — массив строк или строка. */
export function toast(lines, type = 'info', timeout = 6000) {
  const el = document.createElement('div')
  el.className = `toast toast--${type}`
  const text = Array.isArray(lines) ? lines : [lines]
  el.innerHTML = text.map(l => `<div>${escapeHtml(l)}</div>`).join('') +
    '<button class="toast__close" aria-label="close">&times;</button>'
  el.querySelector('button').addEventListener('click', () => el.remove())
  host().append(el)
  if (timeout) setTimeout(() => el.remove(), timeout)
  return el
}

/** Полупрозрачный оверлей «Подождите…». Возвращает функцию закрытия. */
export function busy(text) {
  const el = document.createElement('div')
  el.className = 'busy-overlay'
  el.innerHTML = `<div class="busy"><div class="busy__spinner"></div><div>${escapeHtml(text)}</div></div>`
  document.body.append(el)
  return () => el.remove()
}
