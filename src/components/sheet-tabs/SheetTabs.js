// Нижняя панель: вкладки листов + строка состояния (Среднее / Количество / Сумма)
// и масштаб — как в Excel.

import {ExcelComponent} from '@core/ExcelComponent'
import {showContextMenu, closeContextMenu} from '@/components/context-menu/contextMenu'
import {confirmDialog, promptDialog} from '@/components/dialog/promptDialog'
import * as actions from '@/redux/actions'
import {escapeHtml} from '@core/utils'
import {formatNumber, isGeneral} from '@core/format/numfmt'
import {t} from '@/i18n'

function fmt(v, f) {
  return formatNumber(v, isGeneral(f) || /[dyhs]/i.test(f || '') ? undefined : f).text
}

export class SheetTabs extends ExcelComponent {
  static className = 'excel__sheet-tabs'

  constructor($root, options) {
    super($root, {
      name: 'SheetTabs',
      listeners: ['click', 'dblclick', 'contextmenu', 'input'],
      subscribe: ['sheets', 'activeSheet'],
      ...options
    })
    this.zoom = 1
  }

  tabsHTML(state) {
    return state.sheets.map((s, i) => `
      <div class="sheet-tab ${i === state.activeSheet ? 'active' : ''}" data-sheet="${i}"
           title="${escapeHtml(s.name)}">${escapeHtml(s.name)}</div>`).join('')
  }

  toHTML() {
    const state = this.store.getState()
    return `
      <div class="tabs-nav">
        <button class="tabs-nav__btn" data-action="prev" title="${escapeHtml(t('tabs.prev'))}"><i class="material-icons">chevron_left</i></button>
        <button class="tabs-nav__btn" data-action="next" title="${escapeHtml(t('tabs.next'))}"><i class="material-icons">chevron_right</i></button>
      </div>
      <div class="tabs-list" data-tabs>${this.tabsHTML(state)}</div>
      <button class="sheet-tab-add" data-action="add-sheet" title="${escapeHtml(t('tabs.add'))}"><i class="material-icons">add</i></button>
      <div class="status" data-status></div>
      <div class="zoom">
        <button class="zoom__btn" data-action="zoom-out">−</button>
        <input type="range" min="50" max="200" step="10" value="100" data-zoom />
        <button class="zoom__btn" data-action="zoom-in">+</button>
        <span class="zoom__val" data-zoom-val>100%</span>
      </div>
    `
  }

  init() {
    super.init()
    this.$on('table:stats', s => this.renderStats(s))
    this.$on('table:zoom', z => {
      this.zoom = z
      const root = this.$root.$el
      root.querySelector('[data-zoom]').value = Math.round(z * 100)
      root.querySelector('[data-zoom-val]').textContent = Math.round(z * 100) + '%'
    })
  }

  renderStats(s) {
    const el = this.$root.$el.querySelector('[data-status]')
    if (!el) return
    if (!s || !s.count) {
      el.innerHTML = `<span class="status__ready">${escapeHtml(t('status.ready'))}</span>`
      return
    }
    const parts = []
    if (s.numCount) parts.push(`${escapeHtml(t('status.average'))}: <b>${escapeHtml(fmt(s.avg, s.fmt))}</b>`)
    parts.push(`${escapeHtml(t('status.count'))}: <b>${s.count}</b>`)
    if (s.numCount) {
      parts.push(`${escapeHtml(t('status.min'))}: <b>${escapeHtml(fmt(s.min, s.fmt))}</b>`)
      parts.push(`${escapeHtml(t('status.max'))}: <b>${escapeHtml(fmt(s.max, s.fmt))}</b>`)
      parts.push(`${escapeHtml(t('status.sum'))}: <b>${escapeHtml(fmt(s.sum, s.fmt))}</b>`)
    }
    el.innerHTML = parts.map(p => `<span>${p}</span>`).join('')
  }

  storeChanged() {
    closeContextMenu()
    const list = this.$root.$el.querySelector('[data-tabs]')
    list.innerHTML = this.tabsHTML(this.store.getState())
    const active = list.querySelector('.active')
    if (active) active.scrollIntoView({block: 'nearest', inline: 'nearest'})
  }

  onInput(e) {
    if (e.target.matches('[data-zoom]')) this.$emit('cmd', 'zoom', +e.target.value / 100)
  }

  onClick(event) {
    const action = event.target.closest('[data-action]')?.dataset.action
    const state = this.store.getState()
    if (action === 'add-sheet') {
      this.$dispatch(actions.addSheet(t('doc.sheetBase')))
      return
    }
    if (action === 'prev' || action === 'next') {
      const i = state.activeSheet + (action === 'next' ? 1 : -1)
      if (i >= 0 && i < state.sheets.length) this.$dispatch(actions.setActiveSheet(i))
      return
    }
    if (action === 'zoom-in' || action === 'zoom-out') {
      this.$emit('cmd', 'zoom', this.zoom + (action === 'zoom-in' ? 0.1 : -0.1))
      return
    }
    const tab = event.target.closest('[data-sheet]')
    if (tab) this.$dispatch(actions.setActiveSheet(+tab.dataset.sheet))
  }

  onDblclick(event) {
    const tab = event.target.closest('[data-sheet]')
    if (tab) this.rename(+tab.dataset.sheet)
  }

  async rename(index) {
    const s = this.store.getState().sheets[index]
    const name = await promptDialog(t('tabs.renameTitle'), s.name)
    if (name !== null && name.trim()) {
      const clean = name.trim().replace(/[\\/?*[\]:]/g, ' ').slice(0, 31)
      this.$dispatch(actions.renameSheet({index, name: clean}))
    }
    this.$emit('cmd', 'focus')
  }

  onContextmenu(event) {
    const tab = event.target.closest('[data-sheet]')
    if (!tab) return
    event.preventDefault()
    const index = +tab.dataset.sheet
    const state = this.store.getState()
    const items = [
      {label: t('tabs.insert'), icon: 'add', onClick: () => this.$dispatch(actions.addSheet(t('doc.sheetBase')))},
      {label: t('tabs.rename'), icon: 'edit', onClick: () => this.rename(index)},
      {label: t('tabs.duplicate'), icon: 'content_copy', onClick: () => this.$dispatch(actions.duplicateSheet(index))}
    ]
    if (state.sheets.length > 1) {
      items.push({divider: true}, {
        label: t('tabs.delete'),
        icon: 'delete',
        danger: true,
        onClick: async () => {
          const ok = await confirmDialog(t('tabs.confirmDelete', {name: state.sheets[index].name}), {
            okLabel: t('tabs.delete'), danger: true
          })
          if (ok) this.$dispatch(actions.deleteSheet(index))
        }
      })
    }
    showContextMenu(event.clientX, event.clientY - 10, items)
  }
}
