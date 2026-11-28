import {
  CHANGE_TEXT,
  CHANGE_STYLES,
  TABLE_RESIZE,
  APPLY_STYLE,
  CHANGE_TITLE,
  UPDATE_DATE,
  TABLE_GROW,
  TABLE_DELETE,
  TABLE_INSERT,
  MERGE_CELLS,
  UNMERGE_CELLS,
  SET_ACTIVE_SHEET,
  ADD_SHEET,
  RENAME_SHEET,
  DELETE_SHEET,
  DUPLICATE_SHEET,
  IMPORT_SHEETS,
  SET_COL_TITLE,
  SET_ROW_TITLE,
  ADD_TABLE,
  REMOVE_TABLE,
  MOVE_TABLE,
  ADD_CHART,
  REMOVE_CHART,
  MOVE_CHART,
  PASTE_RANGE,
  SET_STATE,
  SET_CELLS,
  PATCH_STYLES,
  SET_BORDERS,
  CLEAR_RANGE,
  AUTOFILL,
  SORT_RANGE,
  SET_FREEZE,
  TOGGLE_GRID,
  MOVE_RANGE,
  SET_NAMES,
  SET_COMMENT,
  SET_VALIDATION,
  ADD_COND_FORMAT,
  CLEAR_COND_FORMATS,
  SET_COND_FORMATS,
  SET_SPARKLINES,
  UPSERT_PIVOT,
  REMOVE_PIVOT,
  UPDATE_CHART,
  SET_AUTOFILTER,
  APPLY_FILTER,
  HIDE_LINES
} from '@/redux/types'
import type {
  Action,
  ChartObject,
  ConditionalFormat,
  SparklineGroup,
  PivotTable,
  AddChartData,
  AddTableData,
  AppState,
  ApplyStyleData,
  AxisIndexData,
  CellRange,
  CellStyles,
  ChangeTextData,
  GrowData,
  MoveChartData,
  MoveTableData,
  PasteRangeData,
  RenameSheetData,
  ResizeData,
  SetTitleData,
  SheetState,
  SetCellsData,
  PatchStylesData,
  SetBordersData,
  ClearRangeData,
  AutofillData,
  SortRangeData,
  MoveRangeData,
  NamedRange,
  SetCommentData,
  SetValidationData,
  CFRule,
  ApplyFilterData,
  HideLinesData
} from '@/redux/types'

export function tableResize(data: ResizeData): Action {
  return {type: TABLE_RESIZE, data}
}

export function updateDate(): Action {
  return {type: UPDATE_DATE}
}

export function changeText(data: ChangeTextData): Action {
  return {type: CHANGE_TEXT, data}
}

export function changeStyles(data: CellStyles): Action {
  return {type: CHANGE_STYLES, data}
}

export function applyStyle(data: ApplyStyleData): Action {
  return {type: APPLY_STYLE, data}
}

export function changeTitle(data: string): Action {
  return {type: CHANGE_TITLE, data}
}

export function tableGrow(data: GrowData): Action {
  return {type: TABLE_GROW, data}
}

export function tableDelete(data: AxisIndexData): Action {
  return {type: TABLE_DELETE, data}
}

export function tableInsert(data: AxisIndexData): Action {
  return {type: TABLE_INSERT, data}
}

export function setActiveSheet(index: number): Action {
  return {type: SET_ACTIVE_SHEET, data: index}
}

export function addSheet(name?: string): Action {
  return {type: ADD_SHEET, data: name}
}

export function renameSheet(data: RenameSheetData): Action {
  return {type: RENAME_SHEET, data}
}

export function deleteSheet(index: number): Action {
  return {type: DELETE_SHEET, data: index}
}

export function duplicateSheet(index: number): Action {
  return {type: DUPLICATE_SHEET, data: index}
}

export function importSheets(data: {title: string; sheets: SheetState[]; names?: NamedRange[]}): Action {
  return {type: IMPORT_SHEETS, data}
}

export function setColTitle(data: SetTitleData): Action {
  return {type: SET_COL_TITLE, data}
}

export function setRowTitle(data: SetTitleData): Action {
  return {type: SET_ROW_TITLE, data}
}

let idCounter = 0

/** Уникальный id для объектов-таблиц и графиков. */
export function genId(prefix: string): string {
  return `${prefix}${Date.now().toString(36)}${(idCounter++).toString(36)}`
}

export function addTable(data: AddTableData): Action {
  return {type: ADD_TABLE, data}
}

export function removeTable(id: string): Action {
  return {type: REMOVE_TABLE, data: id}
}

export function addChart(data: AddChartData): Action {
  return {type: ADD_CHART, data}
}

export function removeChart(id: string): Action {
  return {type: REMOVE_CHART, data: id}
}

export function updateChart(id: string, patch: Partial<Omit<ChartObject, 'id'>>): Action {
  return {type: UPDATE_CHART, data: {id, patch}}
}

/** Создать или обновить сводную: вывод пишется в ячейки листа sheet. */
export function upsertPivot(
    sheet: number, pivot: PivotTable, cells: Record<string, string>, styles: Record<string, CellStyles>,
    widths?: Record<number, number>
): Action {
  return {type: UPSERT_PIVOT, data: {sheet, pivot, cells, styles, widths}}
}

export function removePivot(sheet: number, id: string): Action {
  return {type: REMOVE_PIVOT, data: {sheet, id}}
}

/** Все спарклайны активного листа. */
export function setSparklines(list: SparklineGroup[]): Action {
  return {type: SET_SPARKLINES, data: list}
}

/** Весь список правил условного форматирования листа («Управление правилами»). */
export function setCondFormats(list: ConditionalFormat[]): Action {
  return {type: SET_COND_FORMATS, data: list}
}

export function moveChart(data: MoveChartData): Action {
  return {type: MOVE_CHART, data}
}

export function moveTable(data: MoveTableData): Action {
  return {type: MOVE_TABLE, data}
}

export function pasteRange(data: PasteRangeData): Action {
  return {type: PASTE_RANGE, data}
}

/** Полная замена состояния (используется undo/redo). */
export function setState(state: AppState): Action {
  return {type: SET_STATE, data: state}
}

export function mergeCells(range: CellRange): Action {
  return {type: MERGE_CELLS, data: range}
}

export function unmergeCells(range: CellRange): Action {
  return {type: UNMERGE_CELLS, data: range}
}

export function setCells(data: SetCellsData): Action {
  return {type: SET_CELLS, data}
}

export function patchStyles(data: PatchStylesData): Action {
  return {type: PATCH_STYLES, data}
}

export function setBorders(data: SetBordersData): Action {
  return {type: SET_BORDERS, data}
}

export function clearRange(data: ClearRangeData): Action {
  return {type: CLEAR_RANGE, data}
}

export function autofill(data: AutofillData): Action {
  return {type: AUTOFILL, data}
}

export function sortRange(data: SortRangeData): Action {
  return {type: SORT_RANGE, data}
}

export function setFreeze(rows: number, cols: number): Action {
  return {type: SET_FREEZE, data: {rows, cols}}
}

export function toggleGrid(): Action {
  return {type: TOGGLE_GRID}
}

export function moveRange(data: MoveRangeData): Action {
  return {type: MOVE_RANGE, data}
}

export function setNames(names: NamedRange[]): Action {
  return {type: SET_NAMES, data: names}
}

export function setComment(data: SetCommentData): Action {
  return {type: SET_COMMENT, data}
}

export function setValidation(data: SetValidationData): Action {
  return {type: SET_VALIDATION, data}
}

export function addCondFormat(range: CellRange, rule: CFRule): Action {
  return {type: ADD_COND_FORMAT, data: {range, rule}}
}

export function clearCondFormats(range: CellRange | null): Action {
  return {type: CLEAR_COND_FORMATS, data: {range}}
}

export function setAutoFilter(range: CellRange | null): Action {
  return {type: SET_AUTOFILTER, data: range}
}

export function applyFilter(data: ApplyFilterData): Action {
  return {type: APPLY_FILTER, data}
}

export function hideLines(data: HideLinesData): Action {
  return {type: HIDE_LINES, data}
}
