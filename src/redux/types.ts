// Константы типов экшенов. `as const`-литералы дают точные типы для discriminated union.
export const TABLE_RESIZE = 'TABLE_RESIZE'
export const CHANGE_TEXT = 'CHANGE_TEXT'
export const APPLY_STYLE = 'APPLY_STYLE'
export const CHANGE_STYLES = 'CHANGE_STYLES'
export const CHANGE_TITLE = 'CHANGE_TITLE'
export const UPDATE_DATE = 'UPDATE_DATE'
export const TABLE_GROW = 'TABLE_GROW'
export const TABLE_DELETE = 'TABLE_DELETE'
export const TABLE_INSERT = 'TABLE_INSERT'
export const SET_ACTIVE_SHEET = 'SET_ACTIVE_SHEET'
export const ADD_SHEET = 'ADD_SHEET'
export const RENAME_SHEET = 'RENAME_SHEET'
export const DELETE_SHEET = 'DELETE_SHEET'
export const DUPLICATE_SHEET = 'DUPLICATE_SHEET'
export const IMPORT_SHEETS = 'IMPORT_SHEETS'
export const SET_COL_TITLE = 'SET_COL_TITLE'
export const SET_ROW_TITLE = 'SET_ROW_TITLE'
export const ADD_TABLE = 'ADD_TABLE'
export const REMOVE_TABLE = 'REMOVE_TABLE'
export const MOVE_TABLE = 'MOVE_TABLE'
export const ADD_CHART = 'ADD_CHART'
export const REMOVE_CHART = 'REMOVE_CHART'
export const MOVE_CHART = 'MOVE_CHART'
export const PASTE_RANGE = 'PASTE_RANGE'
export const MERGE_CELLS = 'MERGE_CELLS'
export const UNMERGE_CELLS = 'UNMERGE_CELLS'
export const SET_STATE = 'SET_STATE'
export const SET_CELLS = 'SET_CELLS'
export const PATCH_STYLES = 'PATCH_STYLES'
export const SET_BORDERS = 'SET_BORDERS'
export const CLEAR_RANGE = 'CLEAR_RANGE'
export const AUTOFILL = 'AUTOFILL'
export const SORT_RANGE = 'SORT_RANGE'
export const SET_FREEZE = 'SET_FREEZE'
export const TOGGLE_GRID = 'TOGGLE_GRID'
export const MOVE_RANGE = 'MOVE_RANGE'

export type BorderStyle = 'thin' | 'medium' | 'thick' | 'dashed' | 'dotted' | 'double'

/** Одна сторона рамки ячейки. */
export interface BorderSide {
  style: BorderStyle
  color: string
}

export interface CellBorder {
  top?: BorderSide
  right?: BorderSide
  bottom?: BorderSide
  left?: BorderSide
}

/** Стили ячейки (CSS-подобные значения + формат числа и рамки). */
export interface CellStyles {
  /** left | center | right | justify; не задано — «по значению», как в Excel. */
  textAlign?: string
  /** top | middle | bottom (по умолчанию bottom). */
  verticalAlign?: string
  fontWeight?: string
  /** none | underline | line-through | underline line-through */
  textDecoration?: string
  fontStyle?: string
  color?: string
  backgroundColor?: string
  /** Размер шрифта в пунктах ("11pt"); старые документы — в px. */
  fontSize?: string
  fontFamily?: string
  /** Перенос текста по словам. */
  wrap?: boolean
  /** Код формата числа Excel ("#,##0.00", "dd.mm.yyyy", "0%"). */
  numFmt?: string
  border?: CellBorder
}

/** Идентификатор ячейки в формате "row:col" (например "2:3"). */
export type CellId = string

/** Прямоугольный диапазон ячеек (0-based, включительно). */
export interface CellRange {
  r1: number
  c1: number
  r2: number
  c2: number
}

/** Именованная таблица-объект внутри листа (оформление диапазона). */
export interface TableObject {
  id: string
  name: string
  range: CellRange
}

export type ChartType = 'bar' | 'line' | 'pie'

/** График-объект внутри листа, строится по диапазону. x/y — позиция карточки. */
export interface ChartObject {
  id: string
  type: ChartType
  title: string
  range: CellRange
  x?: number
  y?: number
}

/** Состояние одного листа таблицы. */
export interface SheetState {
  name: string
  dataState: Record<CellId, string>
  stylesState: Record<CellId, CellStyles>
  rowState: Record<string, number>
  colState: Record<string, number>
  rowsCount: number
  colsCount: number
  colTitles: Record<string, string>
  rowTitles: Record<string, string>
  tables: TableObject[]
  charts: ChartObject[]
  /** Объединённые ячейки: левая-верхняя — главная, остальные скрыты. */
  merges: CellRange[]
  /** Закреплённые области: число строк сверху и столбцов слева. */
  freeze?: {rows: number; cols: number}
  /** Ширина столбца и высота строки по умолчанию (px), из импортированного файла. */
  defaultColWidth?: number
  defaultRowHeight?: number
  /** Скрыть линии сетки. */
  hideGrid?: boolean
}

/** Документ: несколько листов + общие поля. */
export interface AppState {
  title: string
  openedDate: string
  currentText: string
  currentStyles: CellStyles
  activeSheet: number
  sheets: SheetState[]
}

// --- Полезные нагрузки экшенов ---

export interface ResizeData {
  value: number
  type: 'col' | 'row'
  id: string
}

export interface ChangeTextData {
  id: CellId
  value: string
  /** Автоформат, назначаемый при вводе (дата для TODAY(), ₽ для суммы рублей). */
  numFmt?: string
}

export interface ApplyStyleData {
  value: CellStyles
  ids: CellId[]
}

export interface GrowData {
  axis: 'row' | 'col'
  count: number
}

/** Удаление/вставка строк или столбцов начиная с индекса (0-based). */
export interface AxisIndexData {
  axis: 'row' | 'col'
  index: number
  /** Сколько линий (по умолчанию 1). */
  count?: number
}

export interface SetTitleData {
  index: number
  title: string
}

export interface RenameSheetData {
  index: number
  name: string
}

export interface AddTableData {
  name: string
  range: CellRange
}

export interface AddChartData {
  type: ChartType
  title: string
  range: CellRange
}

export interface MoveChartData {
  id: string
  x: number
  y: number
}

/** Перемещение таблицы-объекта на смещение в ячейках. */
export interface MoveTableData {
  id: string
  dRow: number
  dCol: number
}

/** Ячейка буфера обмена: сырое значение + (опционально) стили. */
export interface ClipCell {
  value: string
  style?: CellStyles
}

/** Вставка прямоугольного блока ячеек начиная с (row, col). */
export interface PasteRangeData {
  row: number
  col: number
  cells: ClipCell[][]
  /** Объединения скопированного блока (координаты относительно его угла). */
  merges?: CellRange[]
}

export interface SetCellsData {
  cells: Record<CellId, string | null>
  styles?: Record<CellId, CellStyles | null>
}

export interface PatchStylesData {
  ids: CellId[]
  patch: CellStyles
}

export interface SetBordersData {
  range: CellRange
  mode: 'all' | 'outer' | 'inner' | 'none' | 'top' | 'bottom' | 'left' | 'right' | 'thickOuter'
  color?: string
}

export interface ClearRangeData {
  range: CellRange
  what: 'contents' | 'formats' | 'all'
}

export interface AutofillData {
  source: CellRange
  target: CellRange
}

export interface SortRangeData {
  range: CellRange
  col: number
  asc: boolean
  header: boolean
}

export interface MoveRangeData {
  range: CellRange
  dRow: number
  dCol: number
}

// --- Discriminated union всех экшенов ---

export type Action =
  | {type: typeof TABLE_RESIZE; data: ResizeData}
  | {type: typeof CHANGE_TEXT; data: ChangeTextData}
  | {type: typeof CHANGE_STYLES; data: CellStyles}
  | {type: typeof APPLY_STYLE; data: ApplyStyleData}
  | {type: typeof CHANGE_TITLE; data: string}
  | {type: typeof UPDATE_DATE}
  | {type: typeof TABLE_GROW; data: GrowData}
  | {type: typeof TABLE_DELETE; data: AxisIndexData}
  | {type: typeof TABLE_INSERT; data: AxisIndexData}
  | {type: typeof SET_ACTIVE_SHEET; data: number}
  | {type: typeof ADD_SHEET; data?: string}
  | {type: typeof RENAME_SHEET; data: RenameSheetData}
  | {type: typeof DELETE_SHEET; data: number}
  | {type: typeof DUPLICATE_SHEET; data: number}
  | {type: typeof IMPORT_SHEETS; data: {title: string; sheets: SheetState[]}}
  | {type: typeof SET_COL_TITLE; data: SetTitleData}
  | {type: typeof SET_ROW_TITLE; data: SetTitleData}
  | {type: typeof ADD_TABLE; data: AddTableData}
  | {type: typeof REMOVE_TABLE; data: string}
  | {type: typeof MOVE_TABLE; data: MoveTableData}
  | {type: typeof ADD_CHART; data: AddChartData}
  | {type: typeof REMOVE_CHART; data: string}
  | {type: typeof MOVE_CHART; data: MoveChartData}
  | {type: typeof PASTE_RANGE; data: PasteRangeData}
  | {type: typeof MERGE_CELLS; data: CellRange}
  | {type: typeof UNMERGE_CELLS; data: CellRange}
  | {type: typeof SET_STATE; data: AppState}
  | {type: typeof SET_CELLS; data: SetCellsData}
  | {type: typeof PATCH_STYLES; data: PatchStylesData}
  | {type: typeof SET_BORDERS; data: SetBordersData}
  | {type: typeof CLEAR_RANGE; data: ClearRangeData}
  | {type: typeof AUTOFILL; data: AutofillData}
  | {type: typeof SORT_RANGE; data: SortRangeData}
  | {type: typeof SET_FREEZE; data: {rows: number; cols: number}}
  | {type: typeof TOGGLE_GRID}
  | {type: typeof MOVE_RANGE; data: MoveRangeData}
