// Мультиязычность: русский, украинский, английский.
// t('key', {param}) — перевод с подстановкой {param}. Язык хранится в localStorage,
// по умолчанию берётся из браузера. Смена языка перерисовывает текущую страницу.

import {ru} from '@/i18n/ru'
import {uk} from '@/i18n/uk'
import {en} from '@/i18n/en'
import {setFormatLocale} from '@core/format/numfmt'
import {setBooleanLabels} from '@core/format/display'
import {setDateInputOrder} from '@core/formula/values'
import {registerSeriesList} from '@/redux/rangeOps'

export type Lang = 'ru' | 'uk' | 'en'
export type Dict = Record<string, string>

export const LANGS: Array<{code: Lang; label: string; short: string}> = [
  {code: 'ru', label: 'Русский', short: 'RU'},
  {code: 'uk', label: 'Українська', short: 'UA'},
  {code: 'en', label: 'English', short: 'EN'}
]

const DICTS: Record<Lang, Dict> = {ru, uk, en}
const STORAGE_KEY = 'excel-lang'
const INTL: Record<Lang, string> = {ru: 'ru-RU', uk: 'uk-UA', en: 'en-US'}

function detect(): Lang {
  try {
    const saved = localStorage.getItem(STORAGE_KEY)
    if (saved === 'ru' || saved === 'uk' || saved === 'en') return saved
  } catch {
    // нет доступа к localStorage
  }
  const nav = typeof navigator !== 'undefined' ? navigator.language.toLowerCase() : 'ru'
  if (nav.startsWith('uk')) return 'uk'
  if (nav.startsWith('ru') || nav.startsWith('be') || nav.startsWith('kk')) return 'ru'
  return 'en'
}

let lang: Lang = typeof window !== 'undefined' ? detect() : 'ru'
const listeners = new Set<(l: Lang) => void>()

export function getLang(): Lang {
  return lang
}

export function intlLocale(): string {
  return INTL[lang]
}

/** Перевод по ключу; {name} в строке заменяется параметром. Нет перевода — английский, затем ключ. */
export function t(key: string, params?: Record<string, string | number>): string {
  const s = DICTS[lang][key] ?? en[key] ?? key
  if (!params) return s
  return s.replace(/\{(\w+)\}/g, (m, k) => (k in params ? String(params[k]) : m))
}

/** Есть ли перевод (для подсказок функций). */
export function hasKey(key: string): boolean {
  return key in DICTS[lang] || key in en
}

function monthNames(locale: string, month: 'long' | 'short'): string[] {
  const out: string[] = []
  for (let m = 0; m < 12; m++) {
    const d = new Date(Date.UTC(2024, m, 15))
    // форма «5 марта» (родительный) для длинных названий в датах
    const parts = new Intl.DateTimeFormat(locale, {day: 'numeric', month, timeZone: 'UTC'}).formatToParts(d)
    const name = parts.find(p => p.type === 'month')?.value ?? ''
    out.push(name.replace(/\.$/, ''))
  }
  return out
}

function standaloneMonths(locale: string): string[] {
  return Array.from({length: 12}, (_, m) =>
    new Intl.DateTimeFormat(locale, {month: 'long', timeZone: 'UTC'}).format(new Date(Date.UTC(2024, m, 15))))
}

function dayNames(locale: string, weekday: 'long' | 'short'): string[] {
  // 07.01.2024 — воскресенье
  return Array.from({length: 7}, (_, i) =>
    new Intl.DateTimeFormat(locale, {weekday, timeZone: 'UTC'}).format(new Date(Date.UTC(2024, 0, 7 + i)))
        .replace(/\.$/, ''))
}

/** Применяет локаль к форматам чисел, логическим значениям и рядам автозаполнения. */
function applyLocale(l: Lang): void {
  const loc = INTL[l]
  setFormatLocale({
    decimal: l === 'en' ? '.' : ',',
    group: l === 'en' ? ',' : ' ',
    months: monthNames(loc, 'long'),
    monthsShort: monthNames(loc, 'short'),
    days: dayNames(loc, 'long'),
    daysShort: dayNames(loc, 'short'),
    dateOrder: l === 'en' ? 'mdy' : 'dmy',
    currency: l === 'en' ? '$' : l === 'uk' ? '₴' : '₽'
  })
  setDateInputOrder(l === 'en' ? 'mdy' : 'dmy')
  setBooleanLabels(t('bool.true'), t('bool.false'))
  // ряды для маркера заполнения: дни и месяцы на всех языках
  for (const code of Object.values(INTL)) {
    registerSeriesList(dayNames(code, 'long'))
    registerSeriesList(dayNames(code, 'short'))
    registerSeriesList(standaloneMonths(code))
    registerSeriesList(monthNames(code, 'short'))
  }
  if (typeof document !== 'undefined') {
    document.documentElement.lang = l
    document.title = t('app.title')
  }
}

export function setLang(l: Lang): void {
  if (l === lang) return
  lang = l
  try {
    localStorage.setItem(STORAGE_KEY, l)
  } catch {
    // язык просто не запомнится
  }
  applyLocale(l)
  listeners.forEach(fn => fn(l))
}

export function onLangChange(fn: (l: Lang) => void): () => void {
  listeners.add(fn)
  return () => listeners.delete(fn)
}

/** Вызывается один раз при старте приложения. */
export function initI18n(): void {
  applyLocale(lang)
}

/** Описание функции формул на текущем языке. */
export function fnDescription(name: string): string {
  return t(`fn.${name}`)
}
