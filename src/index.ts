import {Router} from '@core/routes/Router'
import {DashboardPage} from '@/pages/DashboardPage'
import {ExcelPage} from '@/pages/ExcelPage'
import {initDocStore} from '@core/docStore'
import {initI18n, onLangChange} from '@/i18n'
import 'normalize.css'
import './scss/index.scss'

async function start(): Promise<void> {
  initI18n()
  await initDocStore()
  const router = new Router('#app', {
    dashboard: DashboardPage,
    excel: ExcelPage
  })
  // смена языка — перерисовываем текущую страницу (документ сохраняется в destroy)
  onLangChange(() => router.changePageHandler())
}

start()
