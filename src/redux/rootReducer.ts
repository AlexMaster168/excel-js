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
import type {Action, AppState, CellRange, NamedRange, SheetState} from '@/redux/types'
import {emptySheet} from '@/redux/initialState'
import {deleteAxis, insertAxis, mergeRange, moveRange, pasteRange, subtractRange, unmergeRange} from '@/redux/sheetOps'
import {dropSheetInFormula, renameSheetInFormula, shiftFormula} from '@core/formula/refShift'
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

/** Применяет f ко всем формулам книги (кроме листа skip) и к именованным диапазонам. */
function rewriteBook(
    state: AppState,
    f: (raw: string) => string,
    skip = -1
): AppState {
  const sheets = state.sheets.map((s, i) => {
    if (i === skip) return s
    let changed = false
    const dataState: Record<string, string> = {}
    for (const id of Object.keys(s.dataState)) {
      const raw = s.dataState[id]
      const next = raw.charCodeAt(0) === 61 ? f(raw) : raw
      if (next !== raw) changed = true
      dataState[id] = next
    }
    return changed ? {...s, dataState} : s
  })
  const names = state.names?.map(n => {
    const next = f('=' + n.ref).slice(1)
    return next === n.ref ? n : {...n, ref: next}
  })
  return {...state, sheets, ...(names ? {names} : {})}
}

/** Вставка/удаление линий: ссылки с других листов и из имён на этот лист тоже едут. */
function shiftBook(state: AppState, axis: 'row' | 'col', kind: 'insert' | 'delete', index: number, count: number): AppState {
  const name = state.sheets[state.activeSheet].name
  return rewriteBook(state, raw => shiftFormula(raw, axis, kind, index, {own: false, sheet: name}, count), state.activeSheet)
}

/** Убирает из списка объектов с диапазоном пересечение с range (объекты режутся). */
function cutRanges<T extends {range: CellRange; id: string}>(list: T[], range: CellRange): T[] {
  const out: T[] = []
  for (const item of list) {
    const parts = subtractRange(item.range, range)
    parts.forEach((part, i) => out.push({...item, range: part, id: i ? genId('x') : item.id}))
  }
  return out
}

const NAME_RE = /^[A-Za-zА-Яа-яЁёІіЇїЄєҐґ_\\][\wА-Яа-яЁёІіЇїЄєҐґ.]*$/

/** Имя допустимо: буквы/цифры/_/., не похоже на ссылку A1 и не TRUE/FALSE. */
export function isValidName(name: string): boolean {
  return NAME_RE.test(name) && !/^[A-Za-z]{1,3}\d+$/.test(name) &&
    !/^(R\d*C\d*|TRUE|FALSE)$/i.test(name) && name.length <= 255
}

function cleanNames(names: NamedRange[]): NamedRange[] {
  const seen = new Set<string>()
  return names.filter(n => {
    const key = n.name.toUpperCase()
    if (!isValidName(n.name) || !n.ref.trim() || seen.has(key)) return false
    seen.add(key)
    return true
  })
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
    case TABLE_DELETE: {
      const count = action.data.count || 1
      const next = updateActiveSheet(state, s => {
        let sh = s
        for (let i = 0; i < count; i++) {
          sh = deleteAxis(sh, action.data.axis, action.data.index)
        }
        return sh
      })
      return shiftBook(next, action.data.axis, 'delete', action.data.index, count)
    }
    case TABLE_INSERT: {
      const count = action.data.count || 1
      const next = updateActiveSheet(state, s => {
        let sh = s
        for (let i = 0; i < count; i++) {
          sh = insertAxis(sh, action.data.axis, action.data.index)
        }
        return sh
      })
      return shiftBook(next, action.data.axis, 'insert', action.data.index, count)
    }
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
      const old = state.sheets[action.data.index]?.name
      if (!name || old === undefined || name === old) {
        return state
      }
      const low = old.toLowerCase()
      const renamed = {
        ...state,
        sheets: state.sheets.map((s, i) => {
          const next = i === action.data.index ? {...s, name} : s
          // спарклайны и сводные с данными на переименованном листе
          const spark = next.sparklines?.some(g => g.source.sheet?.toLowerCase() === low)
          const piv = next.pivots?.some(p => p.source.sheet.toLowerCase() === low)
          if (!spark && !piv) return next
          return {
            ...next,
            ...(spark ? {sparklines: next.sparklines!.map(g => (g.source.sheet?.toLowerCase() === low ? {...g, source: {...g.source, sheet: name}} : g))} : {}),
            ...(piv ? {pivots: next.pivots!.map(p => (p.source.sheet.toLowerCase() === low ? {...p, source: {...p.source, sheet: name}} : p))} : {})
          }
        })
      }
      // ссылки Старое!A1 во всех формулах и именах -> Новое!A1
      return rewriteBook(renamed, raw => renameSheetInFormula(raw, old, name))
    }
    case DELETE_SHEET: {
      // последний лист не удаляем — документ не может быть пустым
      if (state.sheets.length <= 1) {
        return state
      }
      const idx = action.data
      const gone = state.sheets[idx]?.name
      const sheets = state.sheets.filter((_, i) => i !== idx)
      const activeSheet = Math.min(state.activeSheet, sheets.length - 1)
      const lowGone = gone?.toLowerCase()
      // спарклайны по данным удалённого листа исчезают
      const cleaned = sheets.map(s => (s.sparklines?.some(g => g.source.sheet?.toLowerCase() === lowGone)
        ? {...s, sparklines: s.sparklines.filter(g => g.source.sheet?.toLowerCase() !== lowGone)}
        : s))
      const next = {...state, sheets: cleaned, activeSheet}
      return gone === undefined ? next : rewriteBook(next, raw => dropSheetInFormula(raw, gone))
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
        names: action.data.names ? cleanNames(action.data.names) : undefined,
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
    case UPDATE_CHART:
      return updateActiveSheet(state, s => ({
        ...s,
        charts: s.charts.map(c => (c.id === action.data.id ? {...c, ...action.data.patch} : c))
      }))
    case SET_COND_FORMATS:
      return updateActiveSheet(state, s => ({...s, condFormats: action.data}))
    case UPSERT_PIVOT: {
      const {sheet: idx, pivot, cells, styles, widths} = action.data
      return {
        ...state,
        sheets: state.sheets.map((s, i) => {
          if (i !== idx) return s
          const old = (s.pivots || []).find(p => p.id === pivot.id)
          const dataState = {...s.dataState}
          const stylesState = {...s.stylesState}
          // прошлый вывод сводной стираем целиком
          if (old?.area) {
            for (let r = old.area.r1; r <= old.area.r2; r++) {
              for (let c = old.area.c1; c <= old.area.c2; c++) {
                delete dataState[`${r}:${c}`]
                delete stylesState[`${r}:${c}`]
              }
            }
          }
          Object.assign(dataState, cells)
          Object.assign(stylesState, styles)
          const area = pivot.area
          const others = (s.pivots || []).filter(p => p.id !== pivot.id)
          return {
            ...s, dataState, stylesState,
            // ширина столбцов по содержимому (только расширяем, как Excel при обновлении)
            colState: widths
              ? {...s.colState, ...Object.fromEntries(Object.entries(widths).map(([c, w]) => [c, Math.max(w, s.colState[+c] || 0)]))}
              : s.colState,
            pivots: [...others, pivot],
            rowsCount: Math.max(s.rowsCount, area ? area.r2 + 2 : 0),
            colsCount: Math.max(s.colsCount, area ? area.c2 + 2 : 0)
          }
        })
      }
    }
    case REMOVE_PIVOT: {
      const {sheet: idx, id} = action.data
      return {
        ...state,
        sheets: state.sheets.map((s, i) => {
          if (i !== idx) return s
          const old = (s.pivots || []).find(p => p.id === id)
          if (!old) return s
          const dataState = {...s.dataState}
          const stylesState = {...s.stylesState}
          if (old.area) {
            for (let r = old.area.r1; r <= old.area.r2; r++) {
              for (let c = old.area.c1; c <= old.area.c2; c++) {
                delete dataState[`${r}:${c}`]
                delete stylesState[`${r}:${c}`]
              }
            }
          }
          return {...s, dataState, stylesState, pivots: (s.pivots || []).filter(p => p.id !== id)}
        })
      }
    }
    case SET_SPARKLINES:
      return updateActiveSheet(state, s => ({...s, sparklines: action.data}))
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
        const {range, what} = action.data
        let next = clearRange(s, range, what)
        if (what === 'formats' || what === 'all') {
          next = unmergeRange(next, range)
          // «Очистить форматы» снимает и условное форматирование диапазона
          if (next.condFormats?.length) next = {...next, condFormats: cutRanges(next.condFormats, range)}
        }
        if (what === 'all' && next.validations?.length) {
          next = {...next, validations: cutRanges(next.validations, range)}
        }
        return next
      })
    case AUTOFILL:
      return updateActiveSheet(state, s => autofill(s, action.data.source, action.data.target))
    case SORT_RANGE:
      return updateActiveSheet(state, s => sortRange(
          s, action.data.range, action.data.col, action.data.asc, action.data.header, action.data.order))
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
    case SET_NAMES:
      return {...state, names: cleanNames(action.data)}
    case SET_COMMENT:
      return updateActiveSheet(state, s => {
        const comments = {...(s.comments || {})}
        const text = action.data.text
        if (text === null || text.trim() === '') delete comments[action.data.id]
        else comments[action.data.id] = text
        return {...s, comments}
      })
    case SET_VALIDATION:
      return updateActiveSheet(state, s => {
        const {range, rule} = action.data
        const kept = cutRanges(s.validations || [], range)
        return {...s, validations: rule ? [...kept, {...rule, id: genId('dv'), range}] : kept}
      })
    case ADD_COND_FORMAT:
      return updateActiveSheet(state, s => ({
        ...s,
        // новое правило — с наивысшим приоритетом, как в Excel
        condFormats: [{id: genId('cf'), range: action.data.range, rule: action.data.rule}, ...(s.condFormats || [])]
      }))
    case CLEAR_COND_FORMATS:
      return updateActiveSheet(state, s => ({
        ...s,
        condFormats: action.data.range ? cutRanges(s.condFormats || [], action.data.range) : []
      }))
    case SET_AUTOFILTER:
      return updateActiveSheet(state, s => {
        // снятие/смена фильтра показывает строки, скрытые прежним фильтром
        let hiddenRows = s.hiddenRows
        if (s.autoFilter && hiddenRows) {
          hiddenRows = {...hiddenRows}
          for (let r = s.autoFilter.range.r1 + 1; r <= s.autoFilter.range.r2; r++) delete hiddenRows[r]
        }
        return {
          ...s,
          hiddenRows,
          autoFilter: action.data ? {range: {...action.data}, columns: {}} : undefined
        }
      })
    case APPLY_FILTER:
      return updateActiveSheet(state, s => {
        if (!s.autoFilter) return s
        const {r1, r2} = s.autoFilter.range
        const hiddenRows = {...(s.hiddenRows || {})}
        for (let r = r1 + 1; r <= r2; r++) delete hiddenRows[r]
        for (const r of action.data.hidden) if (r > r1 && r <= r2) hiddenRows[r] = true
        return {...s, hiddenRows, autoFilter: {...s.autoFilter, columns: action.data.columns}}
      })
    case HIDE_LINES:
      return updateActiveSheet(state, s => {
        const field = action.data.axis === 'row' ? 'hiddenRows' : 'hiddenCols'
        const map = {...(s[field] || {})}
        const count = action.data.axis === 'row' ? s.rowsCount : s.colsCount
        for (let i = action.data.from; i <= action.data.to; i++) {
          if (action.data.hidden) map[i] = true
          else delete map[i]
        }
        // нельзя скрыть всё
        if (Object.keys(map).length >= count) return s
        return {...s, [field]: map}
      })
    default:
      return state
  }
}
