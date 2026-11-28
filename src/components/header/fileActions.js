// Открытие и сохранение файлов: общий код для шапки таблицы и дашборда.

import {parseSpreadsheetFile} from '@core/xlsx/import'
import {exportCsv, exportXlsx} from '@core/xlsx/export'
import {busy, toast} from '@/components/dialog/toast'
import {getLang, t} from '@/i18n'

export const ACCEPT = '.xlsx,.xlsm,.xls,.ods,.csv,.tsv,.txt'

/** Выбор файла через системный диалог. */
export function pickFile() {
  return new Promise(resolve => {
    const input = document.createElement('input')
    input.type = 'file'
    input.accept = ACCEPT
    input.style.display = 'none'
    input.addEventListener('change', () => {
      resolve(input.files && input.files[0] ? input.files[0] : null)
      input.remove()
    })
    document.body.append(input)
    input.click()
  })
}

/** Разбирает файл с индикатором и уведомлениями. null — не получилось. */
export async function readSpreadsheet(file) {
  const done = busy(t('import.loading', {name: file.name}))
  try {
    const res = await parseSpreadsheetFile(file)
    const cells = res.sheets.reduce((n, s) => n + Object.keys(s.dataState).length, 0)
    const lines = [t('import.done', {name: file.name, sheets: res.sheets.length, cells})]
    for (const w of res.warnings) lines.push(t(w.key, w.params))
    toast(lines, res.warnings.length ? 'warning' : 'success', res.warnings.length ? 12000 : 4000)
    return res
  } catch (e) {
    toast([t('import.failed', {name: file.name}), String(e && e.message ? e.message : e)], 'error', 10000)
    return null
  } finally {
    done()
  }
}

export async function saveAs(state, kind) {
  try {
    if (kind === 'csv') {
      exportCsv(state, getLang() === 'en' ? ',' : ';')
    } else {
      const done = busy(t('export.saving'))
      try {
        await exportXlsx(state)
      } finally {
        done()
      }
    }
  } catch (e) {
    toast([t('export.failed'), String(e && e.message ? e.message : e)], 'error', 10000)
  }
}
