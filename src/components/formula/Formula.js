// Строка формул: поле имени (A1 / переход по ссылке), кнопки ✕ ✓ fx, поле ввода
// и диалог «Вставить функцию» с поиском, категориями и описаниями на трёх языках.

import {ExcelComponent} from '@core/ExcelComponent'
import {FUNCTION_LIST, CATEGORIES} from '@core/formula'
import {escapeHtml} from '@core/utils'
import {fnDescription, t} from '@/i18n'
import {assistKeydown, hideAssist, updateAssist} from '@/components/formula/assist'

export class Formula extends ExcelComponent {
  static className = 'excel__formula'

  constructor($root, options) {
    super($root, {
      name: 'Formula',
      listeners: ['input', 'keydown', 'click', 'focusin', 'focusout'],
      ...options
    })
    this.panelOpen = false
    this.search = ''
    this.category = 'all'
    this.selectedFn = null
    this.editing = false
  }

  toHTML() {
    return `
      <input class="namebox" data-namebox spellcheck="false" title="${escapeHtml(t('formula.nameBox'))}" />
      <div class="formula__buttons">
        <button class="fx-btn" data-fx="cancel" title="${escapeHtml(t('formula.cancel'))}">
          <i class="material-icons" data-fx="cancel">close</i></button>
        <button class="fx-btn" data-fx="enter" title="${escapeHtml(t('formula.enter'))}">
          <i class="material-icons" data-fx="enter">check</i></button>
        <button class="fx-btn fx-btn--fx" data-fx="toggle" title="${escapeHtml(t('formula.insertFunction'))}">
          <i data-fx="toggle">fx</i></button>
      </div>
      <textarea id="formula" class="formula-input" rows="1" spellcheck="false"
                aria-label="${escapeHtml(t('formula.bar'))}"></textarea>
      <div class="formula__dialog" data-fx-panel>
        <div class="formula__dialog-head">
          <span class="formula__dialog-title">${escapeHtml(t('formula.insertFunction'))}</span>
          <input type="text" class="formula__search" placeholder="${escapeHtml(t('formula.search'))}" data-fx-search />
          <div class="formula__tabs" data-fx-tabs></div>
        </div>
        <div class="formula__dialog-body">
          <div class="formula__fnlist" data-fx-list></div>
          <div class="formula__fninfo" data-fx-info></div>
        </div>
      </div>
    `
  }

  init() {
    super.init()
    const root = this.$root.$el
    this.input = root.querySelector('#formula')
    this.namebox = root.querySelector('[data-namebox]')
    this.panel = root.querySelector('[data-fx-panel]')
    this.tabs = root.querySelector('[data-fx-tabs]')
    this.list = root.querySelector('[data-fx-list]')
    this.info = root.querySelector('[data-fx-info]')
    this.renderTabs()
    this.renderList()
    this.renderInfo(null)

    this.$on('table:select', info => {
      this.current = info
      this.editing = false
      this.$root.$el.classList.remove('editing')
      if (document.activeElement !== this.namebox) this.namebox.value = info.ref
      if (document.activeElement !== this.input) {
        this.setText(info.raw)
        this.input.classList.toggle('ghost', !!info.ghost)
      }
    })
    this.$on('editor:input', text => {
      this.editing = true
      this.$root.$el.classList.add('editing')
      if (document.activeElement !== this.input) this.setText(text)
    })
    this.$on('formula:openPanel', () => this.togglePanel(true))
    this.input.addEventListener('keyup', e => {
      if (e.key.startsWith('Arrow') || e.key === 'Home' || e.key === 'End') updateAssist(this.input)
    })
    this.onDocDown = e => {
      if (this.panelOpen && !this.panel.contains(e.target) && !e.target.closest('[data-fx="toggle"]')) {
        this.togglePanel(false)
      }
    }
    document.addEventListener('mousedown', this.onDocDown)
  }

  destroy() {
    document.removeEventListener('mousedown', this.onDocDown)
    super.destroy()
  }

  setText(text) {
    this.input.value = text ?? ''
    this.fitHeight()
  }

  fitHeight() {
    const el = this.input
    el.style.height = 'auto'
    const lines = Math.min(6, (el.value.match(/\n/g) || []).length + 1)
    el.style.height = Math.max(24, lines * 18 + 6) + 'px'
  }

  // ---------------- диалог функций ----------------

  togglePanel(force) {
    this.panelOpen = typeof force === 'boolean' ? force : !this.panelOpen
    this.panel.classList.toggle('open', this.panelOpen)
    if (this.panelOpen) {
      this.renderList()
      this.panel.querySelector('[data-fx-search]').focus()
    }
  }

  filtered() {
    const q = this.search.trim().toLowerCase()
    return FUNCTION_LIST.filter(f => {
      if (this.category !== 'all' && f.category !== this.category) return false
      if (!q) return true
      return f.name.toLowerCase().includes(q) || fnDescription(f.name).toLowerCase().includes(q)
    })
  }

  renderTabs() {
    const cats = ['all', ...CATEGORIES]
    this.tabs.innerHTML = cats.map(c => `
      <button class="formula__tab ${this.category === c ? 'active' : ''}" data-cat="${c}">${escapeHtml(t('fncat.' + c))}</button>
    `).join('')
  }

  renderList() {
    const items = this.filtered().map(f => `
      <div class="formula__fn ${this.selectedFn === f.name ? 'active' : ''}" data-fn="${f.name}">
        <span class="formula__fn-name" data-fn="${f.name}">${f.name}</span>
        <span class="formula__fn-cat" data-fn="${f.name}">${escapeHtml(t('fncat.' + f.category))}</span>
      </div>
    `).join('')
    this.list.innerHTML = items || `<div class="formula__empty">${escapeHtml(t('formula.notFound'))}</div>`
  }

  renderInfo(name) {
    const f = name && FUNCTION_LIST.find(x => x.name === name)
    if (!f) {
      this.info.innerHTML = `<div class="formula__hint">${escapeHtml(t('formula.pick'))}</div>`
      return
    }
    this.info.innerHTML = `
      <div class="formula__info-name">${f.name}</div>
      <div class="formula__info-syntax">${escapeHtml(f.syntax)}</div>
      <div class="formula__info-desc">${escapeHtml(fnDescription(f.name))}</div>
      <button class="formula__insert" data-fx-insert>${escapeHtml(t('formula.insert'))}</button>
    `
  }

  insertFunction(name) {
    this.togglePanel(false)
    const el = this.input
    el.focus()
    let text = el.value
    let pos = el.selectionStart ?? text.length
    if (!text.startsWith('=')) {
      text = '='
      pos = 1
    }
    const ins = `${name}()`
    el.value = text.slice(0, pos) + ins + text.slice(pos)
    el.setSelectionRange(pos + ins.length - 1, pos + ins.length - 1)
    this.$emit('formula:input', el.value)
    updateAssist(el)
  }

  // ---------------- события ----------------

  onFocusin(e) {
    if (e.target === this.input) {
      // формула ячейки разлива — только подсказка: правка начинается с пустой строки
      if (this.input.classList.contains('ghost')) {
        this.input.classList.remove('ghost')
        this.setText('')
      }
      this.$emit('formula:focus', this.input)
      this.editing = true
      this.$root.$el.classList.add('editing')
    } else if (e.target === this.namebox) {
      this.namebox.select()
    }
  }

  onFocusout(e) {
    if (e.target === this.input) hideAssist()
    if (e.target === this.namebox && this.current) this.namebox.value = this.current.ref
  }

  onClick(event) {
    const target = event.target
    const fx = target.closest('[data-fx]')?.dataset.fx
    if (fx === 'toggle') {
      this.togglePanel()
      return
    }
    if (fx === 'cancel') {
      this.$emit('formula:cancel')
      return
    }
    if (fx === 'enter') {
      this.$emit('formula:commit', 'Enter', false, true)
      return
    }
    if (target.closest('[data-fx-insert]')) {
      if (this.selectedFn) this.insertFunction(this.selectedFn)
      return
    }
    const fnEl = target.closest('[data-fn]')
    if (fnEl) {
      if (this.selectedFn === fnEl.dataset.fn && event.detail > 1) {
        this.insertFunction(this.selectedFn)
        return
      }
      this.selectedFn = fnEl.dataset.fn
      this.renderList()
      this.renderInfo(this.selectedFn)
      return
    }
    const catEl = target.closest('[data-cat]')
    if (catEl) {
      this.category = catEl.dataset.cat
      this.renderTabs()
      this.renderList()
      return
    }
    if (target === this.input) updateAssist(this.input)
  }

  onInput(event) {
    if (event.target === this.input) {
      this.fitHeight()
      this.$emit('formula:input', this.input.value)
      updateAssist(this.input)
      return
    }
    if (event.target.matches('[data-fx-search]')) {
      this.search = event.target.value
      this.renderList()
    }
  }

  onKeydown(event) {
    if (event.target === this.namebox) {
      if (event.key === 'Enter') {
        event.preventDefault()
        this.$emit('namebox:goto', this.namebox.value)
      } else if (event.key === 'Escape') {
        event.preventDefault()
        this.namebox.value = this.current ? this.current.ref : ''
        this.$emit('formula:cancel')
      }
      return
    }
    if (event.target.matches('[data-fx-search]')) {
      if (event.key === 'Escape') this.togglePanel(false)
      if (event.key === 'Enter') {
        const first = this.filtered()[0]
        if (first) this.insertFunction(this.selectedFn || first.name)
      }
      return
    }
    if (event.target !== this.input) return
    if (assistKeydown(event)) return
    if (event.key === 'Enter' && !event.altKey) {
      event.preventDefault()
      hideAssist()
      this.$emit('formula:commit', 'Enter', event.shiftKey)
    } else if (event.key === 'Enter' && event.altKey) {
      event.preventDefault()
      const el = this.input
      const pos = el.selectionStart
      el.value = el.value.slice(0, pos) + '\n' + el.value.slice(el.selectionEnd)
      el.setSelectionRange(pos + 1, pos + 1)
      this.onInput({target: el})
    } else if (event.key === 'Tab') {
      event.preventDefault()
      hideAssist()
      this.$emit('formula:commit', 'Tab', event.shiftKey)
    } else if (event.key === 'Escape') {
      event.preventDefault()
      hideAssist()
      this.$emit('formula:cancel')
    }
  }
}
