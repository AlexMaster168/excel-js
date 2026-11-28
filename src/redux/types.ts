import type {IconSetName} from '@core/format/icons'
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
export const SET_NAMES = 'SET_NAMES'
export const SET_COMMENT = 'SET_COMMENT'
export const SET_VALIDATION = 'SET_VALIDATION'
export const ADD_COND_FORMAT = 'ADD_COND_FORMAT'
export const CLEAR_COND_FORMATS = 'CLEAR_COND_FORMATS'
export const SET_COND_FORMATS = 'SET_COND_FORMATS'
export const SET_SPARKLINES = 'SET_SPARKLINES'
export const UPSERT_PIVOT = 'UPSERT_PIVOT'
export const REMOVE_PIVOT = 'REMOVE_PIVOT'
export const UPDATE_CHART = 'UPDATE_CHART'
export const SET_AUTOFILTER = 'SET_AUTOFILTER'
export const APPLY_FILTER = 'APPLY_FILTER'
export const HIDE_LINES = 'HIDE_LINES'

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

export type ChartType = 'bar' | 'hbar' | 'line' | 'pie' | 'area' | 'scatter' | 'doughnut'
/** Накопление: суммы или нормированное к 100 %. */
export type ChartStack = 'stacked' | 'percent'

/** График-объект внутри листа, строится по диапазону. x/y — позиция карточки. */
export interface ChartObject {
  id: string
  type: ChartType
  title: string
  range: CellRange
  x?: number
  y?: number
  /** Индексы серий на вспомогательной оси (у гистограммы они рисуются линией). */
  secondary?: number[]
  /** Накопление у гистограммы, линейчатой и диаграммы с областями. */
  stack?: ChartStack
}

/** Группа спарклайнов: графики в ячейках location по строкам/столбцам source. */
export interface SparklineGroup {
  id: string
  type: 'line' | 'column' | 'winloss'
  /** Ячейки со спарклайнами (одна строка или один столбец). */
  location: CellRange
  /** Данные; sheet — имя другого листа (не задано — этот лист). */
  source: {sheet?: string; range: CellRange}
  color: string
  negativeColor?: string
  /** Точки на линии. */
  markers?: boolean
  /** Выделить максимум и минимум. */
  highLow?: boolean
}

export type PivotAgg = 'sum' | 'count' | 'average' | 'max' | 'min'
export type PivotShow = 'total' | 'col' | 'row'
export type DateUnit = 'years' | 'quarters' | 'months'

/**
 * Сводная таблица. Результат записывается в ячейки листа (на него можно ссылаться
 * формулами), определение хранится, чтобы обновлять и менять поля.
 */
export interface PivotTable {
  id: string
  name: string
  /** Источник с шапкой: имя листа и диапазон. */
  source: {sheet: string; range: CellRange}
  /** Левый верхний угол на листе сводной. */
  at: {r: number; c: number}
  /**
   * Поля строк и столбцов — номера полей: сначала столбцы источника (0 — первый),
   * затем поля групп дат из groups (как в кэше Excel).
   */
  rows: number[]
  cols: number[]
  /** Значения; show — дополнительное вычисление: доля от общего итога, итога столбца или строки. */
  values: Array<{field: number; agg: PivotAgg; show?: PivotShow}>
  /** Фильтр отчёта: оставить строки, где поле равно одному из значений (пусто — все). */
  filters?: Array<{field: number; values: string[]}>
  /** Группы дат: поле источника по годам, кварталам или месяцам — новые поля после исходных. */
  groups?: Array<{field: number; by: DateUnit}>
  /** Подписи последнего построения (для записи живой сводной в файл). */
  names?: {fields: string[]; captions: string[]; items: Record<number, string[]>; values?: string}
  /** Область последнего вывода (очищается при обновлении). */
  area?: CellRange
}

/** Именованный диапазон или константа книги («Диспетчер имён»). */
export interface NamedRange {
  name: string
  /** Формула без '=' : "Лист1!$A$1:$A$10", "0.2", "SUM(Цены)". */
  ref: string
  comment?: string
}

export type CompareOperator =
  | 'between' | 'notBetween' | 'equal' | 'notEqual'
  | 'greaterThan' | 'lessThan' | 'greaterThanOrEqual' | 'lessThanOrEqual'

export type ValidationType = 'list' | 'whole' | 'decimal' | 'date' | 'time' | 'textLength' | 'custom'

/** Проверка данных (Данные → Проверка данных). */
export interface DataValidation {
  id: string
  range: CellRange
  type: ValidationType
  operator?: CompareOperator
  /**
   * list: значения через запятую ("Да,Нет") или формула ("=$A$1:$A$5");
   * остальные — число/дата или формула ("=B1").
   */
  formula1: string
  formula2?: string
  allowBlank?: boolean
  errorStyle?: 'stop' | 'warning' | 'information'
  errorTitle?: string
  error?: string
  promptTitle?: string
  prompt?: string
}

/** Оформление, которое накладывает правило условного форматирования. */
export interface CFStyle {
  color?: string
  backgroundColor?: string
  fontWeight?: string
  fontStyle?: string
  textDecoration?: string
}

export type CFRule =
  | {type: 'cellIs'; operator: CompareOperator; formula1: string; formula2?: string; style: CFStyle}
  | {type: 'containsText'; operator: 'containsText' | 'notContains' | 'beginsWith' | 'endsWith'; text: string; style: CFStyle}
  | {type: 'top10'; rank: number; percent?: boolean; bottom?: boolean; style: CFStyle}
  | {type: 'aboveAverage'; below?: boolean; style: CFStyle}
  | {type: 'duplicateValues'; unique?: boolean; style: CFStyle}
  | {type: 'blanks'; not?: boolean; style: CFStyle}
  | {type: 'expression'; formula: string; style: CFStyle}
  | {type: 'colorScale'; colors: string[]}
  /** Гистограмма; отрицательные значения рисуются negativeColor влево от оси. */
  | {type: 'dataBar'; color: string; negativeColor?: string}
  /**
   * Набор значков: значок i, если значение ≥ порога i (пороги — проценты диапазона,
   * процентили или числа). reverse — порядок значков наоборот, showValue: false — только значок.
   */
  | {type: 'iconSet'; set: IconSetName; thresholds?: number[]; kind?: 'percent' | 'percentile' | 'number'; reverse?: boolean; showValue?: boolean}

/** Правило условного форматирования на диапазоне (выше в списке — приоритетнее). */
export interface ConditionalFormat {
  id: string
  range: CellRange
  rule: CFRule
}

/** Условие пользовательского фильтра («больше 100», «начинается с А»). */
export type FilterOperator =
  | 'equal' | 'notEqual' | 'greaterThan' | 'greaterThanOrEqual' | 'lessThan' | 'lessThanOrEqual'
  | 'beginsWith' | 'notBeginsWith' | 'endsWith' | 'notEndsWith' | 'contains' | 'notContains'

export interface FilterCondition {
  op: FilterOperator
  /** Значение как его ввели (число, дата или текст; * и ? — подстановочные знаки). */
  value: string
}

/**
 * Отбор по столбцу автофильтра: либо список допустимых показанных значений
 * ('' — пустые), либо одно-два условия через И/ИЛИ.
 */
export interface ColumnFilter {
  values?: string[]
  /** Группы дат (год, год+месяц, день) — дерево дат в окне фильтра; вместе с values через ИЛИ. */
  dates?: Array<{y: number; m?: number; d?: number}>
  custom?: {and: boolean; items: FilterCondition[]}
  /** Первые/последние N элементов или N %. */
  top10?: {top: boolean; percent: boolean; count: number}
  /** Выше/ниже среднего. */
  dynamic?: 'aboveAverage' | 'belowAverage'
  /** По цвету заливки или шрифта ('none' — без заливки). */
  color?: {kind: 'fill' | 'font'; color: string}
}

export interface AutoFilter {
  /** Диапазон с шапкой (первая строка — кнопки фильтра). */
  range: CellRange
  /** Ключ — абсолютный индекс столбца. */
  columns: Record<string, ColumnFilter>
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
  /** Спарклайны. */
  sparklines?: SparklineGroup[]
  /** Сводные таблицы на этом листе. */
  pivots?: PivotTable[]
  /** Объединённые ячейки: левая-верхняя — главная, остальные скрыты. */
  merges: CellRange[]
  /** Закреплённые области: число строк сверху и столбцов слева. */
  freeze?: {rows: number; cols: number}
  /** Ширина столбца и высота строки по умолчанию (px), из импортированного файла. */
  defaultColWidth?: number
  defaultRowHeight?: number
  /** Скрыть линии сетки. */
  hideGrid?: boolean
  /** Примечания к ячейкам. */
  comments?: Record<CellId, string>
  validations?: DataValidation[]
  condFormats?: ConditionalFormat[]
  autoFilter?: AutoFilter
  /** Скрытые строки/столбцы (вручную или фильтром). */
  hiddenRows?: Record<string, true>
  hiddenCols?: Record<string, true>
}

/** Документ: несколько листов + общие поля. */
export interface AppState {
  title: string
  openedDate: string
  currentText: string
  currentStyles: CellStyles
  activeSheet: number
  sheets: SheetState[]
  /** Именованные диапазоны книги. */
  names?: NamedRange[]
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
  stack?: ChartStack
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
  what: 'contents' | 'formats' | 'all' | 'comments'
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
  /** Готовый порядок строк (по вычисленным значениям) — иначе сортировка по сырым. */
  order?: number[]
}

export interface SetCommentData {
  id: CellId
  /** null — удалить примечание. */
  text: string | null
}

export interface SetValidationData {
  range: CellRange
  /** null — снять проверку с диапазона. */
  rule: Omit<DataValidation, 'id' | 'range'> | null
}

export interface ClearCondFormatsData {
  /** null — со всего листа. */
  range: CellRange | null
}

export interface ApplyFilterData {
  columns: Record<string, ColumnFilter>
  /** Строки диапазона, которые нужно скрыть (остальные в диапазоне показываются). */
  hidden: number[]
}

export interface HideLinesData {
  axis: 'row' | 'col'
  from: number
  to: number
  hidden: boolean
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
  | {type: typeof IMPORT_SHEETS; data: {title: string; sheets: SheetState[]; names?: NamedRange[]}}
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
  | {type: typeof SET_NAMES; data: NamedRange[]}
  | {type: typeof SET_COMMENT; data: SetCommentData}
  | {type: typeof SET_VALIDATION; data: SetValidationData}
  | {type: typeof ADD_COND_FORMAT; data: {range: CellRange; rule: CFRule}}
  | {type: typeof CLEAR_COND_FORMATS; data: ClearCondFormatsData}
  | {type: typeof SET_COND_FORMATS; data: ConditionalFormat[]}
  | {type: typeof SET_SPARKLINES; data: SparklineGroup[]}
  | {type: typeof UPSERT_PIVOT; data: {sheet: number; pivot: PivotTable; cells: Record<string, string>; styles: Record<string, CellStyles>; widths?: Record<number, number>}}
  | {type: typeof REMOVE_PIVOT; data: {sheet: number; id: string}}
  | {type: typeof UPDATE_CHART; data: {id: string; patch: Partial<Omit<ChartObject, 'id'>>}}
  | {type: typeof SET_AUTOFILTER; data: CellRange | null}
  | {type: typeof APPLY_FILTER; data: ApplyFilterData}
  | {type: typeof HIDE_LINES; data: HideLinesData}
