import { create } from 'zustand'
import { en } from './en.ts'
import { pt } from './pt-BR.ts'
import type { Catalog } from './types.ts'

type Language = 'pt-BR' | 'en'
const catalogs: Record<Language, Catalog> = { 'pt-BR': pt, en }

const saved = (): Language => {
  try {
    return localStorage.getItem('agropontos.language') === 'en' ? 'en' : 'pt-BR'
  } catch {
    return 'pt-BR'
  }
}

const useLanguage = create<{ language: Language; toggle(): void }>()((set, get) => ({
  language: saved(),
  toggle() {
    const language = get().language === 'en' ? 'pt-BR' : 'en'
    try {
      localStorage.setItem('agropontos.language', language)
    } catch {
      // Private windows may refuse storage. The choice then lasts until the page closes.
    }
    document.documentElement.lang = language
    set({ language })
  },
}))

export const useText = (): Catalog => catalogs[useLanguage((s) => s.language)]
export const useToggleLanguage = () => useLanguage((s) => s.toggle)
export const applyLanguage = () => {
  document.documentElement.lang = saved()
}
