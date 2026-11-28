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
  MERGE_CELLS,
  UNMERGE_CELLS,
  SET_STATE,
  SET_CELLS,
  PATCH_STYLES,
  SET_BORDERS,
  CLEAR_RANGE,
  AUTOFILL,
  SORT_RANGE,
  SET_FREEZE,
  TOGGLE_GRID,
  MOVE_RANGE
} from '@/redux/types'
import type {Action, AppState, SheetState} from '@/redux/types'
import {emptySheet} from '@/redux/initialState'
import {deleteAxis, insertAxis, mergeRange, moveRange, pasteRange, unmergeRange} from '@/redux/sheetOps'
import {genId} from '@/redux/actions'
import {clone} from '@core/utils'
import {applyBorders, autofill, clearRange, patchStyles, setCells, sortRange} from '@/redux/rangeOps'

/** Применяет изменение только к активному листу (иммутабельно). */
function updateActiveSheet(
    state: AppState,
    patch: (sheet: SheetState) => SheetState
): AppState {
  return {
    ...state,
    sheets: state.sheets.map((s, i) => (i === state.activeSheet ? patch(s) : s))
  }
}

function setOrDelete(
    map: Record<string, string>,
    index: number,
    title: string
): Record<string, string> {
  const next = {...map}
  const t = title.trim()
  if (t === '') {
    delete next[index]
  } else {
    next[index] = t
  }
  return next
}

export function rootReducer(state: AppState, action: Action): AppState {
  switch (action.type) {
    case TABLE_RESIZE: {
      const field = action.data.type === 'col' ? 'colState' : 'rowState'
      return updateActiveSheet(state, s => ({
        ...s,
        [field]: {...s[field], [action.data.id]: action.data.value}
      }))
    }
    case CHANGE_TEXT: {
      const {id, value, numFmt} = action.data
      return {
        ...updateActiveSheet(state, s => {
          const next = setCells(s, {[id]: value})
          return numFmt && !s.stylesState[id]?.numFmt
            ? patchStyles(next, [id], {numFmt})
            : next
        }),
        currentText: value
      }
    }
    case CHANGE_STYLES:
      return {...state, currentStyles: action.data}
    case APPLY_STYLE: {
      const {ids, value} = action.data
      return {
        ...updateActiveSheet(state, s => patchStyles(s, ids, value)),
        currentStyles: {...state.currentStyles, ...value}
      }
    }
    case CHANGE_TITLE:
      return {...state, title: action.data}
    case UPDATE_DATE:
      return {...state, openedDate: new Date().toJSON()}
    case TABLE_GROW: {
      const field = action.data.axis === 'row' ? 'rowsCount' : 'colsCount'
      return updateActiveSheet(state, s => ({
        ...s,
        [field]: s[field] + action.data.count
      }))
    }
    case TABLE_DELETE:
      return updateActiveSheet(state, s => {
        let next = s
        for (let i = 0; i < (action.data.count || 1); i++) {
          next = deleteAxis(next, action.data.axis, action.data.index)
        }
        return next
      })
    case TABLE_INSERT:
      return updateActiveSheet(state, s => {
        let next = s
        for (let i = 0; i < (action.data.count || 1); i++) {
          next = insertAxis(next, action.data.axis, action.data.index)
        }
        return next
      })
    case SET_ACTIVE_SHEET: {
      const idx = action.data
      if (idx < 0 || idx >= state.sheets.length) {
        return state
      }
      return {...state, activeSheet: idx}
    }
    case ADD_SHEET: {
      const taken = new Set(state.sheets.map(s => s.name.toLowerCase()))
      // имя приходит из UI на текущем языке («Лист», «Sheet», «Аркуш»)
      const base = (action.data || 'Лист').replace(/\d+$/, '')
      let n = state.sheets.length + 1
      while (taken.has(`${base}${n}`.toLowerCase())) {
        n++
      }
      const name = `${base}${n}`
      return {
        ...state,
        sheets: [...state.sheets, emptySheet(name)],
        activeSheet: state.sheets.length
      }
    }
    case RENAME_SHEET: {
      const name = action.data.name.trim()
      if (!name) {
        return state
      }
      return {
        ...state,
        sheets: state.sheets.map((s, i) =>
          i === action.data.index ? {...s, name} : s)
      }
    }
    case DELETE_SHEET: {
      // последний лист не удаляем — документ не может быть пустым
      if (state.sheets.length <= 1) {
        return state
      }
      const idx = action.data
      const sheets = state.sheets.filter((_, i) => i !== idx)
      const activeSheet = Math.min(state.activeSheet, sheets.length - 1)
      return {...state, sheets, activeSheet}
    }
    case DUPLICATE_SHEET: {
      const idx = action.data
      const src = state.sheets[idx]
      if (!src) {
        return state
      }
      const taken = new Set(state.sheets.map(s => s.name.toLowerCase()))
      let k = 2
      while (taken.has(`${src.name} (${k})`.toLowerCase())) k++
      const copy: SheetState = {...clone(src), name: `${src.name} (${k})`}
      const sheets = [
        ...state.sheets.slice(0, idx + 1),
        copy,
        ...state.sheets.slice(idx + 1)
      ]
      return {...state, sheets, activeSheet: idx + 1}
    }
    case IMPORT_SHEETS:
      return {
        ...state,
        title: action.data.title,
        sheets: action.data.sheets.length ? action.data.sheets : [emptySheet()],
        activeSheet: 0
      }
    case SET_COL_TITLE:
      return updateActiveSheet(state, s => ({
        ...s,
        colTitles: setOrDelete(s.colTitles, action.data.index, action.data.title)
      }))
    case SET_ROW_TITLE:
      return updateActiveSheet(state, s => ({
        ...s,
        rowTitles: setOrDelete(s.rowTitles, action.data.index, action.data.title)
      }))
    case ADD_TABLE:
      return updateActiveSheet(state, s => ({
        ...s,
        tables: [...s.tables, {id: genId('tbl'), ...action.data}]
      }))
    case REMOVE_TABLE:
      return updateActiveSheet(state, s => ({
        ...s,
        tables: s.tables.filter(t => t.id !== action.data)
      }))
    case ADD_CHART:
      return updateActiveSheet(state, s => ({
        ...s,
        charts: [...s.charts, {id: genId('cht'), ...action.data}]
      }))
    case REMOVE_CHART:
      return updateActiveSheet(state, s => ({
        ...s,
        charts: s.charts.filter(c => c.id !== action.data)
      }))
    case MOVE_CHART:
      return updateActiveSheet(state, s => ({
        ...s,
        charts: s.charts.map(c =>
          c.id === action.data.id
            ? {...c, x: action.data.x, y: action.data.y}
            : c)
      }))
    case MOVE_TABLE:
      return updateActiveSheet(state, s => {
        const t = s.tables.find(x => x.id === action.data.id)
        if (!t) {
          return s
        }
        const {dRow, dCol} = action.data
        const moved = moveRange(s, t.range, dRow, dCol)
        if (moved === s) {
          return s // смещение за край — no-op
        }
        const range = {
          r1: t.range.r1 + dRow,
          c1: t.range.c1 + dCol,
          r2: t.range.r2 + dRow,
          c2: t.range.c2 + dCol
        }
        return {
          ...moved,
          tables: moved.tables.map(x => (x.id === action.data.id ? {...x, range} : x)),
          // график, построенный ровно по этой таблице, едет вместе с ней
          charts: moved.charts.map(c => JSON.stringify(c.range) === JSON.stringify(t.range)
            ? {...c, range}
            : c)
        }
      })
    case PASTE_RANGE:
      return updateActiveSheet(state, s =>
        pasteRange(s, action.data.row, action.data.col, action.data.cells, action.data.merges))
    case MERGE_CELLS:
      return updateActiveSheet(state, s => mergeRange(s, action.data))
    case UNMERGE_CELLS:
      return updateActiveSheet(state, s => unmergeRange(s, action.data))
    case SET_STATE:
      // полная замена (undo/redo) — состояние уже валидный снимок
      return action.data
    case SET_CELLS:
      return updateActiveSheet(state, s => setCells(s, action.data.cells, action.data.styles))
    case PATCH_STYLES:
      return updateActiveSheet(state, s => patchStyles(s, action.data.ids, action.data.patch))
    case SET_BORDERS:
      return updateActiveSheet(state, s =>
        applyBorders(s, action.data.range, action.data.mode, action.data.color))
    case CLEAR_RANGE:
      return updateActiveSheet(state, s => {
        const next = clearRange(s, action.data.range, action.data.what)
        return action.data.what === 'contents' ? next : unmergeRange(next, action.data.range)
      })
    case AUTOFILL:
      return updateActiveSheet(state, s => autofill(s, action.data.source, action.data.target))
    case SORT_RANGE:
      return updateActiveSheet(state, s => sortRange(
          s, action.data.range, action.data.col, action.data.asc, action.data.header))
    case SET_FREEZE:
      return updateActiveSheet(state, s => ({
        ...s,
        freeze: action.data.rows || action.data.cols ? {...action.data} : undefined
      }))
    case TOGGLE_GRID:
      return updateActiveSheet(state, s => ({...s, hideGrid: !s.hideGrid}))
    case MOVE_RANGE:
      return updateActiveSheet(state, s =>
        moveRange(s, action.data.range, action.data.dRow, action.data.dCol))
    default:
      return state
  }
}
