import {describe, expect, it} from 'vitest'
import {readFileSync, readdirSync, statSync} from 'node:fs'
import {join, resolve} from 'node:path'
import {ru} from '@/i18n/ru'
import {uk} from '@/i18n/uk'
import {en} from '@/i18n/en'
import {FUNCTION_LIST, CATEGORIES} from '@core/formula'

const SRC = resolve(import.meta.dirname, '..')

function files(dir: string): string[] {
  return readdirSync(dir).flatMap(name => {
    const p = join(dir, name)
    if (statSync(p).isDirectory()) return files(p)
    return /\.(js|ts)$/.test(name) && !/\.test\.ts$/.test(name) ? [p] : []
  })
}

describe('переводы', () => {
  it('у всех языков одинаковый набор ключей', () => {
    const keys = Object.keys(en).sort()
    expect(Object.keys(ru).sort()).toEqual(keys)
    expect(Object.keys(uk).sort()).toEqual(keys)
  })

  it('каждый ключ из кода есть в словаре', () => {
    const used = new Set<string>()
    for (const f of files(SRC).filter(p => !/[\\/]i18n[\\/]/.test(p))) {
      const text = readFileSync(f, 'utf-8')
      for (const m of text.matchAll(/\bt\(\s*'([a-zA-Z0-9_.]+)'/g)) used.add(m[1])
      for (const m of text.matchAll(/'((?:rb|menu|dialog|import|chart)\.[a-zA-Z]+)'/g)) used.add(m[1])
    }
    const dynamic = [
      ...['all', ...CATEGORIES].map(c => 'fncat.' + c),
      ...['general', 'number', 'currency', 'accounting', 'percent', 'date', 'longdate', 'time', 'datetime', 'scientific', 'text', 'custom'].map(k => 'fmt.' + k),
      ...['bottom', 'top', 'left', 'right', 'all', 'outer', 'thickOuter', 'inner', 'none'].map(k => 'border.' + k),
      ...['SUM', 'AVERAGE', 'COUNT', 'MAX', 'MIN'].map(k => 'autosum.' + k)
    ]
    const missing = [...used, ...dynamic].filter(k => !k.endsWith('.') && !(k in en))
    expect(missing).toEqual([])
  })

  it('у каждой функции есть описание на всех языках', () => {
    const missing = FUNCTION_LIST.map(f => 'fn.' + f.name).filter(k => !(k in ru) || !(k in uk) || !(k in en))
    expect(missing).toEqual([])
  })
})
