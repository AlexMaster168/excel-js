// Форматы чисел Excel: "General", "0.00", "#,##0.00 ₽", "0%", "dd.mm.yyyy",
// "hh:mm:ss", "[Red]-0.00", "0.00E+00", секции "pos;neg;zero;text", [h]:mm и т.д.
// Разделители и названия месяцев берутся из текущей локали (setFormatLocale).

import {formatGeneral, serialToParts} from '@core/formula/values'

export interface FormatLocale {
  decimal: string
  group: string
  months: string[]
  monthsShort: string[]
  days: string[]
  daysShort: string[]
  /** Порядок частей короткой даты. */
  dateOrder: 'dmy' | 'mdy'
  /** Символ валюты по умолчанию. */
  currency: string
}

const EN: FormatLocale = {
  decimal: '.',
  group: ',',
  months: ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August',
    'September', 'October', 'November', 'December'],
  monthsShort: ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'],
  days: ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'],
  daysShort: ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'],
  dateOrder: 'mdy',
  currency: '$'
}

let locale: FormatLocale = EN

export function setFormatLocale(l: Partial<FormatLocale>): void {
  locale = {...EN, ...l}
}

export function getFormatLocale(): FormatLocale {
  return locale
}

export interface Formatted {
  text: string
  color?: string
}

const COLORS: Record<string, string> = {
  black: '#000000', blue: '#0000FF', cyan: '#00FFFF', green: '#008000',
  magenta: '#FF00FF', red: '#FF0000', white: '#FFFFFF', yellow: '#FFFF00'
}

type Tok =
  | {t: 'lit'; v: string}
  | {t: 'date'; v: string}
  | {t: 'num'; v: string} // 0 # ? . , % E+ E-
  | {t: 'text'} // @
  | {t: 'elapsed'; v: string} // [h] [mm] [ss]

interface Section {
  toks: Tok[]
  color?: string
  cond?: {op: string; value: number}
  isDate: boolean
  hasNumber: boolean
}

const cache = new Map<string, Section[]>()

function splitSections(fmt: string): string[] {
  const out: string[] = []
  let cur = ''
  let inQ = false
  let inB = false
  for (let i = 0; i < fmt.length; i++) {
    const ch = fmt[i]
    if (ch === '\\' && !inQ) {
      cur += ch + (fmt[i + 1] ?? '')
      i++
      continue
    }
    if (ch === '"') inQ = !inQ
    else if (!inQ && ch === '[') inB = true
    else if (!inQ && ch === ']') inB = false
    if (ch === ';' && !inQ && !inB) {
      out.push(cur)
      cur = ''
    } else {
      cur += ch
    }
  }
  out.push(cur)
  return out
}

function parseSection(src: string): Section {
  const toks: Tok[] = []
  const sec: Section = {toks, isDate: false, hasNumber: false}
  let i = 0
  const lit = (v: string) => {
    const last = toks[toks.length - 1]
    if (last && last.t === 'lit') last.v += v
    else toks.push({t: 'lit', v})
  }
  while (i < src.length) {
    const ch = src[i]
    const rest = src.slice(i)
    if (ch === '"') {
      const j = src.indexOf('"', i + 1)
      lit(src.slice(i + 1, j < 0 ? undefined : j))
      i = j < 0 ? src.length : j + 1
      continue
    }
    if (ch === '\\') {
      lit(src[i + 1] ?? '')
      i += 2
      continue
    }
    if (ch === '_') { // пробел шириной символа
      lit(' ')
      i += 2
      continue
    }
    if (ch === '*') { // заполнитель — игнорируем
      i += 2
      continue
    }
    if (ch === '[') {
      const j = src.indexOf(']', i)
      const inner = src.slice(i + 1, j < 0 ? undefined : j)
      i = j < 0 ? src.length : j + 1
      const low = inner.toLowerCase()
      if (COLORS[low]) {
        sec.color = COLORS[low]
      } else if (/^color\d+$/.test(low)) {
        sec.color = undefined
      } else if (/^(h+|m+|s+)$/.test(low)) {
        toks.push({t: 'elapsed', v: low})
        sec.isDate = true
      } else if (inner.startsWith('$')) {
        // [$₽-419] -> «₽»; [$-409] -> ничего
        const sym = inner.slice(1).split('-')[0]
        if (sym) lit(sym)
      } else {
        const m = /^(<=|>=|<>|<|>|=)(-?[\d.]+)$/.exec(inner)
        if (m) sec.cond = {op: m[1], value: Number(m[2])}
      }
      continue
    }
    const dm = /^(yyyy|yy|y|mmmmm|mmmm|mmm|mm|m|dddd|ddd|dd|d|hh|h|ss|s|am\/pm|a\/p|e)/i.exec(rest)
    if (dm && !(dm[0].toLowerCase() === 'e' && /^e[+-]/i.test(rest))) {
      if (dm[0].toLowerCase() === 'e') {
        lit('e')
        i++
        continue
      }
      toks.push({t: 'date', v: dm[0]})
      sec.isDate = true
      i += dm[0].length
      continue
    }
    if (/^e[+-]/i.test(rest)) {
      toks.push({t: 'num', v: rest.slice(0, 2).toUpperCase()})
      i += 2
      continue
    }
    if ('0#?.,%'.includes(ch)) {
      toks.push({t: 'num', v: ch})
      if (ch !== ',' && ch !== '%' && ch !== '.') sec.hasNumber = true
      i++
      continue
    }
    if (ch === '@') {
      toks.push({t: 'text'})
      i++
      continue
    }
    lit(ch)
    i++
  }
  // в дате "." после секунд — доли секунды, а "," — литерал
  if (sec.isDate) {
    sec.toks = toks.map(t => (t.t === 'num' && !/[0]/.test(t.v) ? {t: 'lit', v: t.v} : t))
    sec.hasNumber = false
  }
  return sec
}

function parseFormat(fmt: string): Section[] {
  let s = cache.get(fmt)
  if (!s) {
    s = splitSections(fmt).map(parseSection)
    cache.set(fmt, s)
  }
  return s
}

export function isGeneral(fmt: string | undefined): boolean {
  return !fmt || /^general$/i.test(fmt.trim()) || fmt.trim() === ''
}

/** Формат является датой/временем. */
export function isDateFormat(fmt: string | undefined): boolean {
  if (isGeneral(fmt)) return false
  return parseFormat(fmt!)[0].isDate
}

/** Формат — текстовый ("@"). */
export function isTextFormat(fmt: string | undefined): boolean {
  return !!fmt && fmt.trim() === '@'
}

function group(intStr: string): string {
  return intStr.replace(/\B(?=(\d{3})+(?!\d))/g, locale.group)
}

function formatDate(serial: number, toks: Tok[]): string {
  const p = serialToParts(serial)
  const hasAmPm = toks.some(t => t.t === 'date' && /^(am\/pm|a\/p)$/i.test(t.v))
  // m — минуты, если стоит после h или перед s
  const isMinute = (idx: number): boolean => {
    for (let j = idx - 1; j >= 0; j--) {
      const t = toks[j]
      if (t.t === 'date' || t.t === 'elapsed') return /^h|^\[?h/i.test(t.v)
    }
    for (let j = idx + 1; j < toks.length; j++) {
      const t = toks[j]
      if (t.t === 'date' || t.t === 'elapsed') return /^s/i.test(t.v)
    }
    return false
  }
  const pad = (n: number, w = 2) => String(n).padStart(w, '0')
  let out = ''
  toks.forEach((t, idx) => {
    if (t.t === 'lit') {
      out += t.v
    } else if (t.t === 'elapsed') {
      const total = serial * 24
      if (t.v[0] === 'h') out += pad(Math.floor(total), t.v.length)
      else if (t.v[0] === 'm') out += pad(Math.floor(total * 60), t.v.length)
      else out += pad(Math.round(total * 3600), t.v.length)
    } else if (t.t === 'num') {
      // доли секунды: ss.00
      if (t.v === '0') out += '0'
      else out += t.v
    } else if (t.t === 'date') {
      const v = t.v.toLowerCase()
      switch (v) {
        case 'yyyy': case 'yyy': out += pad(p.y, 4); break
        case 'yy': case 'y': out += pad(p.y % 100); break
        case 'mmmmm': out += locale.months[p.m - 1][0]; break
        case 'mmmm': out += locale.months[p.m - 1]; break
        case 'mmm': out += locale.monthsShort[p.m - 1]; break
        case 'mm': out += isMinute(idx) ? pad(p.mi) : pad(p.m); break
        case 'm': out += isMinute(idx) ? String(p.mi) : String(p.m); break
        case 'dddd': out += locale.days[p.dow]; break
        case 'ddd': out += locale.daysShort[p.dow]; break
        case 'dd': out += pad(p.d); break
        case 'd': out += String(p.d); break
        case 'hh': out += pad(hasAmPm ? (p.h % 12 || 12) : p.h); break
        case 'h': out += String(hasAmPm ? (p.h % 12 || 12) : p.h); break
        case 'ss': out += pad(p.s); break
        case 's': out += String(p.s); break
        case 'am/pm': out += p.h < 12 ? 'AM' : 'PM'; break
        case 'a/p': out += p.h < 12 ? 'A' : 'P'; break
      }
    }
  })
  return out
}

function formatNum(value: number, toks: Tok[]): string {
  // разметка числовой части
  const numIdx = toks.map((t, i) => (t.t === 'num' ? i : -1)).filter(i => i >= 0)
  let percent = 0
  let sci: string | null = null
  let decPos = -1
  let intPh = 0
  let intZeros = 0
  let decZeros = 0
  let decPh = 0
  let thousands = false
  let expZeros = 0
  let lastPh = -1
  toks.forEach((t, i) => {
    if (t.t !== 'num') {
      if (t.t === 'lit' && t.v.includes('%')) percent += (t.v.match(/%/g) || []).length
      return
    }
    if (t.v === '%') percent++
    else if (t.v === '.' && decPos < 0 && !sci) decPos = i
    else if (t.v.startsWith('E')) sci = t.v
    else if (t.v === ',') {
      // запятая между плейсхолдерами — разделитель тысяч
      if (decPos < 0 && !sci) thousands = true
    } else if (sci) {
      if (t.v === '0') expZeros++
    } else if (decPos < 0) {
      intPh++
      if (t.v === '0') intZeros++
      lastPh = i
    } else {
      decPh++
      if (t.v === '0') decZeros++
      lastPh = i
    }
  })
  // запятые сразу после последнего плейсхолдера — деление на 1000
  let scale = 0
  for (let j = lastPh + 1; j < toks.length; j++) {
    const t = toks[j]
    if (t.t === 'num' && t.v === ',') scale++
    else if (t.t === 'num' && t.v === '.') continue
    else break
  }
  if (scale && thousands) {
    // если это хвостовые запятые, они не означают группировку
    const commaIdx = toks.findIndex((t, i) => t.t === 'num' && t.v === ',' && i < lastPh)
    if (commaIdx < 0) thousands = false
  }
  let v = Math.abs(value) * Math.pow(100, percent) / Math.pow(1000, scale)

  let numStr: string
  if (sci) {
    let exp = v === 0 ? 0 : Math.floor(Math.log10(v))
    let mant = v / Math.pow(10, exp)
    mant = Number(mant.toFixed(decPh))
    if (mant >= 10) {
      mant /= 10
      exp++
    }
    const ms = mant.toFixed(decPh).split('.')
    numStr = ms[0] + (decPh ? locale.decimal + ms[1] : '') + 'E' +
      (exp < 0 ? '-' : sci === 'E+' ? '+' : '') + String(Math.abs(exp)).padStart(expZeros || 1, '0')
  } else {
    const fixed = (Math.round((v + Number.EPSILON) * Math.pow(10, decPh)) / Math.pow(10, decPh)).toFixed(decPh)
    let [ip, fp = ''] = fixed.split('.')
    // хвостовые нули для # и ?
    while (fp.length > decZeros && fp.endsWith('0')) fp = fp.slice(0, -1)
    if (ip === '0' && intZeros === 0) ip = ''
    ip = ip.padStart(intZeros, '0')
    if (thousands) ip = group(ip)
    numStr = ip + (decPos >= 0 && (fp.length || decZeros) ? locale.decimal + fp : '')
    if (decPos >= 0 && !fp.length && decPh > 0 && decZeros === 0) {
      numStr = ip // "0.##" для целого — без висящей запятой
    }
    v = Number(fixed)
  }
  // собираем: литералы до первого плейсхолдера, число, литералы после
  const first = numIdx.length ? numIdx[0] : toks.length
  let out = ''
  let placed = false
  toks.forEach((t, i) => {
    if (t.t === 'lit') {
      out += t.v
    } else if (t.t === 'num' && !placed && i >= first) {
      out += numStr
      placed = true
    } else if (t.t === 'num' && t.v === '%') {
      out += '%'
    }
  })
  if (!placed) out += numStr
  return out
}

function pickSection(sections: Section[], value: number): {sec: Section; neg: boolean} {
  const conds = sections.filter(s => s.cond)
  if (conds.length) {
    for (const s of sections) {
      if (!s.cond) continue
      const {op, value: c} = s.cond
      const ok = op === '>' ? value > c : op === '<' ? value < c : op === '>=' ? value >= c
        : op === '<=' ? value <= c : op === '=' ? value === c : value !== c
      if (ok) return {sec: s, neg: false}
    }
    const rest = sections.find(s => !s.cond)
    return {sec: rest || sections[0], neg: value < 0}
  }
  const numeric = sections.filter((s, i) => i < 3 && !(s.toks.length === 1 && s.toks[0].t === 'text'))
  if (value > 0 || numeric.length === 1) return {sec: numeric[0] || sections[0], neg: value < 0}
  if (value < 0) return {sec: numeric[1] || numeric[0], neg: !numeric[1]}
  return {sec: numeric[2] || numeric[0], neg: false}
}

/** Форматирует число по коду формата Excel. */
export function formatNumber(value: number, fmt: string | undefined): Formatted {
  if (!isFinite(value)) return {text: '#NUM!'}
  if (isGeneral(fmt)) {
    return {text: localizeGeneral(formatGeneral(value))}
  }
  if (isTextFormat(fmt)) {
    return {text: localizeGeneral(formatGeneral(value))}
  }
  const sections = parseFormat(fmt!)
  const {sec, neg} = pickSection(sections, value)
  let text: string
  if (sec.isDate) {
    if (value < 0) return {text: '#'.repeat(8)}
    text = formatDate(value, sec.toks)
  } else if (!sec.hasNumber && !sec.toks.some(t => t.t === 'num')) {
    // секция без плейсхолдеров — только литералы ("-" для нуля и т.п.)
    text = sec.toks.map(t => (t.t === 'lit' ? t.v : t.t === 'text' ? '' : '')).join('')
  } else {
    text = formatNum(value, sec.toks)
    if (neg && value < 0 && Math.abs(value) > 0) {
      // ноль после округления не получает минус
      if (/[1-9]/.test(text)) text = '-' + text
    }
  }
  return {text, color: sec.color}
}

/** Текст по формату (4-я секция или "@"). */
export function formatText(text: string, fmt: string | undefined): Formatted {
  if (!fmt || isGeneral(fmt)) return {text}
  const sections = parseFormat(fmt)
  const sec = sections.length >= 4 ? sections[3]
    : sections.find(s => s.toks.some(t => t.t === 'text'))
  if (!sec) return {text}
  return {
    text: sec.toks.map(t => (t.t === 'lit' ? t.v : t.t === 'text' ? text : '')).join(''),
    color: sec.color
  }
}

/** Десятичный разделитель локали в числе формата «Общий». */
export function localizeGeneral(s: string): string {
  return locale.decimal === '.' ? s : s.replace('.', locale.decimal)
}

// ---------------- готовые форматы для тулбара ----------------

export type FormatKind =
  | 'general' | 'number' | 'currency' | 'accounting' | 'percent' | 'date' | 'longdate'
  | 'time' | 'datetime' | 'scientific' | 'text' | 'custom'

/** Код формата по виду. symbol — валюта («₽», «$», «€», «₴»). */
export function presetFormat(
    kind: FormatKind,
    symbol = locale.currency,
    dateOrder = locale.dateOrder
): string {
  const short = dateOrder === 'mdy' ? 'mm/dd/yyyy' : 'dd.mm.yyyy'
  switch (kind) {
    case 'number': return '#,##0.00'
    case 'currency': return symbol === '$' ? '"$"#,##0.00' : `#,##0.00 "${symbol}"`
    case 'accounting': return symbol === '$'
      ? '_("$"* #,##0.00_);_("$"* (#,##0.00);_("$"* "-"??_);_(@_)'
      : `#,##0.00 "${symbol}";-#,##0.00 "${symbol}";"-" "${symbol}"`
    case 'percent': return '0%'
    case 'date': return short
    case 'longdate': return dateOrder === 'mdy' ? 'dddd, mmmm d, yyyy' : 'd mmmm yyyy'
    case 'time': return 'hh:mm:ss'
    case 'datetime': return short + ' hh:mm'
    case 'scientific': return '0.00E+00'
    case 'text': return '@'
    default: return 'General'
  }
}

/** Определяет вид формата (для подсветки в выпадающем списке). */
export function formatKind(fmt: string | undefined): FormatKind {
  if (isGeneral(fmt)) return 'general'
  const f = fmt!
  if (f === '@') return 'text'
  const s = parseFormat(f)[0]
  if (s.isDate) {
    const hasDate = s.toks.some(t => t.t === 'date' && /^[ydm]/i.test(t.v) && !/^mm?$/i.test(t.v)) ||
      s.toks.some(t => t.t === 'date' && /^d/i.test(t.v))
    const hasTime = s.toks.some(t => (t.t === 'date' && /^[hs]/i.test(t.v)) || t.t === 'elapsed')
    if (hasDate && hasTime) return 'datetime'
    if (hasTime) return 'time'
    return /mmmm|dddd/i.test(f) ? 'longdate' : 'date'
  }
  if (/E[+-]/i.test(f)) return 'scientific'
  if (/%/.test(f.replace(/"[^"]*"/g, ''))) return 'percent'
  if (/[$€₽₴£¥]|\[\$/.test(f)) return /\*/.test(f) ? 'accounting' : 'currency'
  if (/[0#]/.test(f)) return 'number'
  return 'custom'
}

/** Увеличивает/уменьшает число знаков после запятой во всех числовых секциях. */
export function changeDecimals(fmt: string | undefined, delta: number, sample = 0): string {
  let f = fmt
  if (isGeneral(f)) {
    // «Общий»: отталкиваемся от текущего числа знаков у значения
    const dec = (String(sample).split('.')[1] || '').length
    f = dec ? '0.' + '0'.repeat(dec) : '0'
  }
  return splitSections(f!).map(sec => {
    if (parseSection(sec).isDate) return sec
    // ищем последнюю группу плейсхолдеров вне кавычек
    const re = /(?:"[^"]*"|\\.|\[[^\]]*\])|([0#?]+(?:[.,][0#?]+)*(?:\.[0#?]*)?)/g
    let last: {start: number; end: number; text: string} | null = null
    let m: RegExpExecArray | null
    while ((m = re.exec(sec))) {
      if (m[1]) last = {start: m.index, end: m.index + m[1].length, text: m[1]}
    }
    if (!last) return sec
    let numPart = last.text
    const dot = numPart.lastIndexOf('.')
    if (delta > 0) {
      numPart = dot >= 0 ? numPart + '0' : numPart + '.0'
    } else if (dot >= 0) {
      numPart = numPart.slice(0, -1)
      if (numPart.endsWith('.')) numPart = numPart.slice(0, -1)
    }
    return sec.slice(0, last.start) + numPart + sec.slice(last.end)
  }).join(';')
}
