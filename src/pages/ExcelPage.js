import {Page} from '@core/Page'
import {createStore} from '@core/createStore'
import {rootReducer} from '@/redux/rootReducer'
import {debounce} from '@core/utils'
import {getDoc, saveDoc} from '@core/docStore'
import {Excel} from '@/components/excel/Excel'
import {Header} from '@/components/header/Header'
import {Toolbar} from '@/components/toolbar/Toolbar'
import {Formula} from '@/components/formula/Formula'
import {Table} from '@/components/table/Table'
import {SheetTabs} from '@/components/sheet-tabs/SheetTabs'
import {enableUndoRedo} from '@core/history'
import {normalizeInitialState} from '@/redux/initialState'
import {t} from '@/i18n'

export class ExcelPage extends Page {
  getRoot() {
    this.id = this.params ? String(this.params) : Date.now().toString()
    const saved = getDoc(this.id)
    const initialState = normalizeInitialState(saved, {
      title: t('doc.defaultTitle'),
      sheet: t('doc.sheetBase') + '1'
    })
    const store = createStore(rootReducer, initialState)
    this.store = store
    this.save = debounce(state => {
      if (!this.deleted) saveDoc(this.id, state)
    }, 400)
    store.subscribe(this.save)
    this.excel = new Excel({
      components: [Header, Toolbar, Formula, Table, SheetTabs],
      store
    })
    this.excel.emitter.subscribe('doc:deleted', () => {
      this.deleted = true
    })
    this.history = enableUndoRedo(store, this.excel.emitter)
    return this.excel.getRoot()
  }

  afterRender() {
    this.excel.init()
  }

  destroy() {
    // сохраняем сразу, не дожидаясь debounce (переход на дашборд, смена языка)
    if (!this.deleted) saveDoc(this.id, this.store.getState())
    this.history.dispose()
    this.excel.destroy()
  }
}
