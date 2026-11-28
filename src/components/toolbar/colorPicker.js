// Палитра цветов как в Excel: цвета темы с оттенками, стандартные цвета,
// «Нет цвета» и произвольный цвет через системный выбор.

import {escapeHtml} from '@core/utils'
import {t} from '@/i18n'

const THEME = ['#FFFFFF', '#000000', '#E7E6E6', '#44546A', '#4472C4', '#ED7D31', '#A5A5A5', '#FFC000', '#5B9BD5', '#70AD47']
const STANDARD = ['#C00000', '#FF0000', '#FFC000', '#FFFF00', '#92D050', '#00B050', '#00B0F0', '#0070C0', '#002060', '#7030A0']
const TINTS = [0.8, 0.6, 0.4, -0.25, -0.5]

function tint(hex, k) {
  const n = parseInt(hex.slice(1), 16)
  const ch = [n >> 16, (n >> 8) & 255, n & 255].map(v => Math.round(k > 0 ? v + (255 - v) * k : v * (1 + k)))
  return '#' + ch.map(v => v.toString(16).padStart(2, '0')).join('').toUpperCase()
}

let open = null

function close() {
  if (open) {
    open.remove()
    open = null
    document.removeEventListener('mousedown', onDoc, true)
  }
}

function onDoc(e) {
  if (open && !open.contains(e.target)) close()
}

export function showColorPicker(anchor, {onPick, allowNone = true, noneLabel}) {
  close()
  const el = document.createElement('div')
  el.className = 'color-picker'
  const sw = c => `<button class="cp-swatch" data-color="${c}" style="background:${c}" title="${c}"></button>`
  const tints = TINTS.map(k => `<div class="cp-row">${THEME.map(c => sw(tint(c, k))).join('')}</div>`).join('')
  el.innerHTML = `
    ${allowNone ? `<button class="cp-none" data-color="">${escapeHtml(noneLabel || t('color.none'))}</button>` : ''}
    <div class="cp-title">${escapeHtml(t('color.theme'))}</div>
    <div class="cp-row">${THEME.map(sw).join('')}</div>
    <div class="cp-tints">${tints}</div>
    <div class="cp-title">${escapeHtml(t('color.standard'))}</div>
    <div class="cp-row">${STANDARD.map(sw).join('')}</div>
    <label class="cp-custom">${escapeHtml(t('color.more'))}<input type="color" value="#3C74FF" /></label>
  `
  el.addEventListener('mousedown', e => {
    if (!e.target.closest('input')) e.preventDefault()
  })
  el.addEventListener('click', e => {
    const b = e.target.closest('[data-color]')
    if (b) {
      close()
      onPick(b.dataset.color || null)
    }
  })
  el.querySelector('input').addEventListener('change', e => {
    close()
    onPick(e.target.value.toUpperCase())
  })
  document.body.append(el)
  const r = anchor.getBoundingClientRect()
  el.style.left = Math.min(r.left, window.innerWidth - el.offsetWidth - 6) + 'px'
  el.style.top = (r.bottom + 2) + 'px'
  open = el
  setTimeout(() => document.addEventListener('mousedown', onDoc, true), 0)
}
