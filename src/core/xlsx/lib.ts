// Ленивые загрузчики библиотек — не попадают в основной бандл.
//  - ExcelJS: чтение и запись .xlsx со стилями, форматами, темами и закреплением.
//  - SheetJS (форк xlsx-js-style): чтение старых .xls и .ods.

import type * as XLSXTypes from 'xlsx-js-style'
import type ExcelJSTypes from 'exceljs'

export type XlsxLib = typeof XLSXTypes
export type ExcelJSLib = typeof ExcelJSTypes

export async function loadXlsx(): Promise<XlsxLib> {
  const mod = await import('xlsx-js-style')
  // CJS-пакет: в зависимости от сборщика API лежит в default или в самом модуле
  return ((mod as unknown as {default?: XlsxLib}).default ?? mod) as XlsxLib
}

export async function loadExcelJS(): Promise<ExcelJSLib> {
  const mod = await import('exceljs')
  return ((mod as unknown as {default?: ExcelJSLib}).default ?? mod) as ExcelJSLib
}
