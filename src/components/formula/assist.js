// Помощник ввода формул (как в Excel): автодополнение имён функций и подсказка
// синтаксиса функции, внутри которой стоит курсор. Работает для редактора ячейки
// и строки формул — один экземпляр на страницу.

import {FUNCTION_LIST, FUNCTIONS} from '@core/formula'
import {escapeHtml} from '@core/utils'
import {fnDescription} from '@/i18n'

// часто используемые функции — выше в списке автодополнения
const POPULAR = ['SUM', 'IF', 'AVERAGE', 'COUNT', 'COUNTA', 'MAX', 'MIN', 'VLOOKUP', 'XLOOKUP',
  'SUMIF', 'SUMIFS', 'COUNTIF', 'COUNTIFS', 'IFERROR', 'INDEX', 'MATCH', 'ROUND', 'TODAY',
  'CONCAT', 'TEXT', 'LEFT', 'RIGHT', 'LEN', 'AND', 'OR', 'DATE']

let popup = null
let tip = null
let items = []
let active = 0
let input = null
let names = []

/** Имена книги — тоже в автодополнении (как в Excel). */
export function setAssistNames(list) {
  names = (list || []).map(n => ({name: n.name, ref: n.ref, isName: true}))
}

function ensure() {
  if (!popup) {
    popup = document.createElement('div')
    popup.className = 'fn-assist'
    popup.addEventListener('mousedown', e => {
      e.preventDefault()
      const el = e.target.closest('[data-fn]')
      if (el) accept(el.dataset.fn)
    })
    document.body.append(popup)
    tip = document.createElement('div')
    tip.className = 'fn-tip'
    document.body.append(tip)
  }
}

/** Имя функции, которое сейчас набирается перед кареткой. */
function typedName(text, caret) {
  if (!text.startsWith('=')) return null
  const before = text.slice(0, caret)
  // внутри строки "..." подсказки не нужны
  if ((before.match(/"/g) || []).length % 2) return null
  const m = /(^|[=(,;+\-*/^&<>:\s])([A-Za-zА-Яа-яЁёІіЇїЄєҐґ_][\wА-Яа-яЁёІіЇїЄєҐґ.]*)$/.exec(before)
  return m ? m[2] : null
}

/** Функция, внутри скобок которой стоит каретка, и номер аргумента. */
function enclosing(text, caret) {
  if (!text.startsWith('=')) return null
  const before = text.slice(1, caret)
  let depth = 0
  let arg = 0
  let inStr = false
  for (let i = before.length - 1; i >= 0; i--) {
    const ch = before[i]
    if (ch === '"') inStr = !inStr
    if (inStr) continue
    if (ch === ')') depth++
    else if (ch === '(') {
      if (depth === 0) {
        const m = /([A-Za-z][A-Za-z0-9.]*)$/.exec(before.slice(0, i))
        return m ? {name: m[1].toUpperCase(), arg} : null
      }
      depth--
    } else if ((ch === ',' || ch === ';') && depth === 0) {
      arg++
    }
  }
  return null
}

function place(el, anchor) {
  const r = anchor.getBoundingClientRect()
  el.style.left = Math.max(4, Math.min(r.left, window.innerWidth - 340)) + 'px'
  el.style.top = Math.min(r.bottom + 2, window.innerHeight - 40) + 'px'
}

function highlightArg(syntax, index) {
  const open = syntax.indexOf('(')
  if (open < 0) return escapeHtml(syntax)
  const name = syntax.slice(0, open)
  const args = syntax.slice(open + 1, syntax.lastIndexOf(')')).split(',').map(s => s.trim())
  const shown = args.map((a, i) => (i === Math.min(index, args.length - 1) ? `<b>${escapeHtml(a)}</b>` : escapeHtml(a)))
  return `${escapeHtml(name)}(${shown.join(', ')})`
}

/** Обновить подсказки для поля ввода (вызывать на input/keyup/click). */
export function updateAssist(el) {
  ensure()
  input = el
  if (!el || document.activeElement !== el) {
    hideAssist()
    return
  }
  const text = el.value
  const caret = el.selectionStart
  const name = typedName(text, caret)
  if (name) {
    const up = name.toUpperCase()
    const rank = f => (f.name === up ? -1 : POPULAR.indexOf(f.name) >= 0 ? POPULAR.indexOf(f.name) : 100)
    const named = names.filter(n => n.name.toUpperCase().startsWith(up))
    items = [...named, ...FUNCTION_LIST.filter(f => f.name.startsWith(up))
        .sort((a, b) => rank(a) - rank(b) || a.name.localeCompare(b.name))]
        .slice(0, 8)
    if (items.length && !(items.length === 1 && items[0].name === up && text[caret] === '(')) {
      active = Math.min(active, items.length - 1)
      popup.innerHTML = items.map((f, i) => `
        <div class="fn-assist__item${i === active ? ' active' : ''}${f.isName ? ' is-name' : ''}" data-fn="${escapeHtml(f.name)}">
          <span class="fn-assist__name">${f.isName ? '<i class="material-icons">label</i>' : ''}${escapeHtml(f.name)}</span>
          <span class="fn-assist__desc">${escapeHtml(f.isName ? '=' + f.ref : fnDescription(f.name))}</span>
        </div>`).join('')
      place(popup, el)
      popup.style.display = 'block'
    } else {
      popup.style.display = 'none'
      items = []
    }
  } else {
    popup.style.display = 'none'
    items = []
    active = 0
  }
  const enc = enclosing(text, caret)
  const fn = enc && FUNCTIONS[enc.name]
  if (fn && !items.length) {
    tip.innerHTML = highlightArg(fn.syntax, enc.arg)
    place(tip, el)
    tip.style.display = 'block'
  } else {
    tip.style.display = 'none'
  }
}

export function hideAssist() {
  if (popup) popup.style.display = 'none'
  if (tip) tip.style.display = 'none'
  items = []
  active = 0
}

function accept(name) {
  if (!input) return
  const text = input.value
  const caret = input.selectionStart
  const typed = typedName(text, caret) || ''
  const start = caret - typed.length
  const isName = names.some(n => n.name === name)
  const insert = isName ? name : name + '('
  input.value = text.slice(0, start) + insert + text.slice(caret)
  const pos = start + insert.length
  input.setSelectionRange(pos, pos)
  input.dispatchEvent(new Event('input', {bubbles: true}))
  hideAssist()
  updateAssist(input)
}

/** Обработка клавиш, пока открыт список. true — клавиша съедена. */
export function assistKeydown(e) {
  if (!items.length || !popup || popup.style.display === 'none') return false
  if (e.key === 'ArrowDown' || e.key === 'ArrowUp') {
    e.preventDefault()
    active = (active + (e.key === 'ArrowDown' ? 1 : items.length - 1)) % items.length
    updateAssist(input)
    return true
  }
  if (e.key === 'Tab') {
    e.preventDefault()
    accept(items[active].name)
    return true
  }
  if (e.key === 'Escape') {
    e.preventDefault()
    hideAssist()
    return true
  }
  return false
}
