import {Page} from '@core/Page'
import {$} from '@core/dom'
import {escapeHtml} from '@core/utils'
import {deleteDoc, flushDocs, listDocs, saveDoc} from '@core/docStore'
import {ActiveRoute} from '@core/routes/ActiveRoute'
import {normalizeInitialState} from '@/redux/initialState'
import {confirmDialog} from '@/components/dialog/promptDialog'
import {pickFile, readSpreadsheet} from '@/components/header/fileActions'
import {demoDocument} from '@/pages/demo'
import {LANGS, getLang, intlLocale, setLang, t} from '@/i18n'

function recordsHtml() {
  const docs = listDocs()
  if (!docs.length) {
    return `<p class="db__empty">${escapeHtml(t('dash.empty'))}</p>`
  }
  const date = d => {
    const dt = new Date(d)
    return isNaN(dt.getTime()) ? '' : dt.toLocaleString(intlLocale(), {dateStyle: 'medium', timeStyle: 'short'})
  }
  return `
    <div class="db__list-header">
      <span>${escapeHtml(t('dash.name'))}</span>
      <span>${escapeHtml(t('dash.sheets'))}</span>
      <span>${escapeHtml(t('dash.opened'))}</span>
      <span></span>
    </div>
    <ul class="db__list">
      ${docs.map(d => `
        <li class="db__record">
          <a href="#excel/${encodeURIComponent(d.id)}"><i class="material-icons">table_view</i>${escapeHtml(d.title)}</a>
          <span>${d.sheets}</span>
          <strong>${escapeHtml(date(d.openedDate))}</strong>
          <button class="db__del" data-del="${escapeHtml(d.id)}" title="${escapeHtml(t('dash.delete'))}">
            <i class="material-icons" data-del="${escapeHtml(d.id)}">delete_outline</i></button>
        </li>`).join('')}
    </ul>`
}

export class DashboardPage extends Page {
  getRoot() {
    const now = Date.now().toString()
    this.$root = $.create('div', 'db').html(`
      <div class="db__header">
        <div class="db__brand"><i class="material-icons">grid_on</i><h1>${escapeHtml(t('app.name'))}</h1></div>
        <select class="db__lang" data-lang aria-label="${escapeHtml(t('header.language'))}">
          ${LANGS.map(l => `<option value="${l.code}"${l.code === getLang() ? ' selected' : ''}>${l.short} · ${l.label}</option>`).join('')}
        </select>
      </div>
      <div class="db__new">
        <div class="db__view">
          <a href="#excel/${now}" class="db__create">
            <i class="material-icons">add</i><span>${escapeHtml(t('dash.new'))}</span>
          </a>
          <button class="db__create db__create--open" data-open>
            <i class="material-icons">folder_open</i><span>${escapeHtml(t('dash.open'))}</span>
            <small>.xlsx · .xls · .ods · .csv</small>
          </button>
          <button class="db__create db__create--demo" data-demo>
            <i class="material-icons">auto_awesome</i><span>${escapeHtml(t('dash.demo'))}</span>
          </button>
        </div>
      </div>
      <div class="db__table db__view" data-records>${recordsHtml()}</div>
    `)
    const el = this.$root.$el
    el.addEventListener('change', e => {
      if (e.target.matches('[data-lang]')) setLang(e.target.value)
    })
    el.addEventListener('click', async e => {
      const del = e.target.closest('[data-del]')
      if (del) {
        e.preventDefault()
        if (await confirmDialog(t('header.confirmDelete'), {okLabel: t('dash.delete'), danger: true})) {
          await deleteDoc(del.dataset.del)
          el.querySelector('[data-records]').innerHTML = recordsHtml()
        }
        return
      }
      if (e.target.closest('[data-open]')) {
        const file = await pickFile()
        if (!file) return
        const res = await readSpreadsheet(file)
        if (!res) return
        const id = Date.now().toString()
        const doc = normalizeInitialState({title: res.title, sheets: res.sheets, names: res.names, openedDate: new Date().toJSON()})
        await saveDoc(id, doc)
        await flushDocs()
        ActiveRoute.navigate(`excel/${id}`)
        return
      }
      if (e.target.closest('[data-demo]')) {
        const id = Date.now().toString()
        await saveDoc(id, demoDocument())
        ActiveRoute.navigate(`excel/${id}`)
      }
    })
    return this.$root
  }
}
