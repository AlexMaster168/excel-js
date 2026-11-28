import {ExcelComponent} from '@core/ExcelComponent'
import {changeTitle, importSheets} from '@/redux/actions'
import {debounce, escapeHtml} from '@core/utils'
import {ActiveRoute} from '@core/routes/ActiveRoute'
import {deleteDoc} from '@core/docStore'
import {showContextMenu} from '@/components/context-menu/contextMenu'
import {confirmDialog} from '@/components/dialog/promptDialog'
import {pickFile, readSpreadsheet, saveAs} from '@/components/header/fileActions'
import {LANGS, getLang, setLang, t} from '@/i18n'

export class Header extends ExcelComponent {
  static className = 'excel__header'

  constructor($root, options) {
    super($root, {name: 'Header', listeners: ['input', 'click', 'change', 'keydown'], ...options})
  }

  prepare() {
    this.onInput = debounce(this.onInput, 300)
  }

  toHTML() {
    const title = this.store.getState().title || t('doc.defaultTitle')
    const b = (action, icon, title) =>
      `<button class="hd-btn" data-button="${action}" title="${escapeHtml(title)}"><i class="material-icons">${icon}</i></button>`
    return `
      <div class="hd-left">
        <a class="hd-logo" href="#" title="${escapeHtml(t('header.home'))}"><i class="material-icons">grid_on</i></a>
        <div class="hd-quick">
          ${b('undo', 'undo', t('header.undo') + ' (Ctrl+Z)')}
          ${b('redo', 'redo', t('header.redo') + ' (Ctrl+Y)')}
        </div>
        <input type="text" class="input hd-title" value="${escapeHtml(title)}" spellcheck="false"
               aria-label="${escapeHtml(t('header.titleLabel'))}" />
      </div>
      <div class="hd-right">
        ${b('import', 'folder_open', t('header.open'))}
        ${b('export', 'save_alt', t('header.save'))}
        <select class="hd-lang" data-lang title="${escapeHtml(t('header.language'))}">
          ${LANGS.map(l => `<option value="${l.code}"${l.code === getLang() ? ' selected' : ''}>${l.short} · ${l.label}</option>`).join('')}
        </select>
        ${b('remove', 'delete_outline', t('header.delete'))}
        ${b('exit', 'home', t('header.home'))}
      </div>
    `
  }

  init() {
    super.init()
    this.$on('header:import', () => this.importFile())
    this.$on('header:export', kind => saveAs(this.store.getState(), kind))
  }

  async importFile() {
    const file = await pickFile()
    if (!file) return
    const res = await readSpreadsheet(file)
    if (!res) return
    this.$dispatch(importSheets({title: res.title, sheets: res.sheets, names: res.names}))
    this.$root.$el.querySelector('.hd-title').value = res.title
  }

  async onClick(event) {
    const button = event.target.closest('[data-button]')?.dataset.button
    if (button === 'undo') {
      this.store.undo()
    } else if (button === 'redo') {
      this.store.redo()
    } else if (button === 'remove') {
      if (await confirmDialog(t('header.confirmDelete'), {okLabel: t('header.delete'), danger: true})) {
        this.$emit('doc:deleted')
        await deleteDoc(ActiveRoute.param)
        ActiveRoute.navigate('')
      }
    } else if (button === 'exit') {
      ActiveRoute.navigate('')
    } else if (button === 'import') {
      this.importFile()
    } else if (button === 'export') {
      const r = event.target.closest('[data-button]').getBoundingClientRect()
      showContextMenu(r.left - 120, r.bottom + 2, [
        {label: t('header.saveXlsx'), icon: 'table_view', onClick: () => saveAs(this.store.getState(), 'xlsx')},
        {label: t('header.saveCsv'), icon: 'description', onClick: () => saveAs(this.store.getState(), 'csv')}
      ])
    }
  }

  onChange(event) {
    if (event.target.matches('[data-lang]')) setLang(event.target.value)
  }

  onKeydown(event) {
    if (event.target.matches('.hd-title') && (event.key === 'Enter' || event.key === 'Escape')) {
      event.preventDefault()
      event.target.blur()
      this.$emit('cmd', 'focus')
    }
  }

  onInput(event) {
    if (event.target.matches('.hd-title')) {
      this.$dispatch(changeTitle(event.target.value.trim() || t('doc.defaultTitle')))
    }
  }
}
