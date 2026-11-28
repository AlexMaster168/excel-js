// Модальные диалоги вместо window.prompt/confirm (те блокируют поток и не стилизуются).
// promptDialog -> Promise<string|null>, confirmDialog -> Promise<boolean>.

import {escapeHtml} from '@core/utils'
import {t} from '@/i18n'

function modal(inner, onSubmit, onCancel, focusSel) {
  const overlay = document.createElement('div')
  overlay.className = 'dialog-overlay'
  overlay.innerHTML = `<form class="dialog">${inner}</form>`
  const finish = fn => {
    document.removeEventListener('keydown', onKey, true)
    overlay.remove()
    fn()
  }
  const onKey = e => {
    if (e.key === 'Escape') {
      e.stopPropagation()
      e.preventDefault()
      finish(onCancel)
    }
  }
  overlay.addEventListener('mousedown', e => {
    e.stopPropagation()
    if (e.target === overlay) finish(onCancel)
  })
  overlay.addEventListener('keydown', e => e.stopPropagation())
  overlay.querySelector('[data-cancel]').addEventListener('click', () => finish(onCancel))
  overlay.querySelector('form').addEventListener('submit', e => {
    e.preventDefault()
    finish(() => onSubmit(overlay))
  })
  document.addEventListener('keydown', onKey, true)
  document.body.append(overlay)
  const f = overlay.querySelector(focusSel)
  if (f) {
    f.focus()
    if (f.select) f.select()
  }
}

export function promptDialog(title, defaultValue = '', {hint = ''} = {}) {
  return new Promise(resolve => {
    modal(`
      <label class="dialog__title">${escapeHtml(title)}</label>
      <input class="dialog__input" type="text" value="${escapeHtml(defaultValue)}" />
      ${hint ? `<div class="dialog__hint">${escapeHtml(hint)}</div>` : ''}
      <div class="dialog__buttons">
        <button type="button" class="dialog__btn" data-cancel>${escapeHtml(t('dialog.cancel'))}</button>
        <button type="submit" class="dialog__btn dialog__btn--primary">${escapeHtml(t('dialog.ok'))}</button>
      </div>`,
    o => resolve(o.querySelector('input').value), () => resolve(null), 'input')
  })
}

export function confirmDialog(text, {okLabel, danger = false} = {}) {
  return new Promise(resolve => {
    modal(`
      <div class="dialog__title">${escapeHtml(text)}</div>
      <div class="dialog__buttons">
        <button type="button" class="dialog__btn" data-cancel>${escapeHtml(t('dialog.cancel'))}</button>
        <button type="submit" class="dialog__btn dialog__btn--primary${danger ? ' dialog__btn--danger' : ''}">${escapeHtml(okLabel || t('dialog.ok'))}</button>
      </div>`,
    () => resolve(true), () => resolve(false), 'button[type=submit]')
  })
}
