// Хранилище документов. Раньше всё лежало в localStorage (~5 МБ на сайт), и импорт
// больших файлов падал с QuotaExceededError. Теперь документы живут в IndexedDB,
// а в памяти держится кэш — чтение синхронное, запись асинхронная.
// Старые документы из localStorage (ключи "excel<id>") переносятся автоматически.

import type {AppState} from '@/redux/types'

const DB_NAME = 'mini-excel'
const STORE = 'docs'
const LEGACY_PREFIX = 'excel'

export interface DocMeta {
  id: string
  title: string
  openedDate: string
  sheets: number
}

const cache = new Map<string, AppState>()
let db: IDBDatabase | null = null
const pending = new Set<Promise<void>>()

function openDb(): Promise<IDBDatabase | null> {
  if (typeof indexedDB === 'undefined') return Promise.resolve(null)
  return new Promise(resolve => {
    try {
      const req = indexedDB.open(DB_NAME, 1)
      req.onupgradeneeded = () => {
        req.result.createObjectStore(STORE)
      }
      req.onsuccess = () => resolve(req.result)
      req.onerror = () => resolve(null)
      req.onblocked = () => resolve(null)
    } catch {
      resolve(null)
    }
  })
}

function tx<T>(mode: IDBTransactionMode, fn: (store: IDBObjectStore) => IDBRequest<T>): Promise<T | null> {
  if (!db) return Promise.resolve(null)
  return new Promise(resolve => {
    try {
      const t = db!.transaction(STORE, mode)
      const req = fn(t.objectStore(STORE))
      req.onsuccess = () => resolve(req.result)
      req.onerror = () => resolve(null)
    } catch {
      resolve(null)
    }
  })
}

function legacyKeys(): string[] {
  const keys: string[] = []
  try {
    for (let i = 0; i < localStorage.length; i++) {
      const key = localStorage.key(i)
      if (key && key.startsWith(LEGACY_PREFIX) && key !== 'excel-lang') keys.push(key)
    }
  } catch {
    // localStorage недоступен (приватный режим) — нечего переносить
  }
  return keys
}

/** Открывает базу, переносит старые документы и загружает всё в кэш. */
export async function initDocStore(): Promise<void> {
  db = await openDb()
  if (db) {
    const all = await new Promise<Array<[string, AppState]>>(resolve => {
      const out: Array<[string, AppState]> = []
      try {
        const req = db!.transaction(STORE, 'readonly').objectStore(STORE).openCursor()
        req.onsuccess = () => {
          const cur = req.result
          if (cur) {
            out.push([String(cur.key), cur.value as AppState])
            cur.continue()
          } else {
            resolve(out)
          }
        }
        req.onerror = () => resolve(out)
      } catch {
        resolve(out)
      }
    })
    all.forEach(([id, doc]) => cache.set(id, doc))
  }
  // миграция из localStorage
  for (const key of legacyKeys()) {
    const id = key.slice(LEGACY_PREFIX.length)
    try {
      const doc = JSON.parse(localStorage.getItem(key) || 'null')
      if (doc && typeof doc === 'object' && !cache.has(id)) {
        cache.set(id, doc)
        if (db) await tx('readwrite', s => s.put(doc, id))
      }
      if (db) localStorage.removeItem(key)
    } catch {
      // битый JSON — пропускаем
    }
  }
}

export function getDoc(id: string): AppState | null {
  return cache.get(id) ?? null
}

/** Сохраняет документ: кэш сразу, база — асинхронно. */
export function saveDoc(id: string, doc: AppState): Promise<void> {
  cache.set(id, doc)
  let p: Promise<void>
  if (db) {
    p = tx('readwrite', s => s.put(doc, id)).then(() => undefined)
  } else {
    p = Promise.resolve().then(() => {
      try {
        localStorage.setItem(LEGACY_PREFIX + id, JSON.stringify(doc))
      } catch {
        // без хранилища документ живёт только в памяти вкладки
      }
    })
  }
  pending.add(p)
  p.finally(() => pending.delete(p))
  return p
}

export function deleteDoc(id: string): Promise<void> {
  cache.delete(id)
  try {
    localStorage.removeItem(LEGACY_PREFIX + id)
  } catch {
    // нет доступа — ничего страшного
  }
  return db ? tx('readwrite', s => s.delete(id)).then(() => undefined) : Promise.resolve()
}

/** Дожидается всех незавершённых записей (перед перезагрузкой страницы). */
export async function flushDocs(): Promise<void> {
  await Promise.all([...pending])
}

export function listDocs(): DocMeta[] {
  return [...cache.entries()]
      .filter(([, d]) => d && typeof d === 'object')
      .map(([id, d]) => ({
        id,
        title: d.title,
        openedDate: d.openedDate,
        sheets: Array.isArray(d.sheets) ? d.sheets.length : 1
      }))
      .sort((a, b) => String(b.openedDate).localeCompare(String(a.openedDate)))
}
