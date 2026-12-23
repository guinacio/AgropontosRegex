import { parseDecimal, type DecimalMark, type Parsed } from './decimal.ts'

export type AreaResult = ({ ok: true } & Parsed) | { ok: false; problem: 'unreadable' | 'alqueire' }

/** Area in hectares. An alqueire has no single size in Brazil, so it needs `alqueireHa` from the user. */
export function parseArea(text: string, mark: DecimalMark, alqueireHa?: number): AreaResult {
  const s = text.replace(/[\u00a0\u202f]/g, ' ').trim()

  const old = /^(\d+)\s*(?:ha|hectares?)\s*,?\s*(\d{1,2})\s*(?:a|ares?)\s*(?:e\s*)?(?:,?\s*(\d{1,2})\s*(?:ca|centiares?))?\.?$/i.exec(s)
  if (old) return { ok: true, value: Number(old[1]) + Number(old[2]) / 100 + Number(old[3] ?? 0) / 10000, step: old[3] ? 0.0001 : 0.01 }
  const dotted = /^(\d+)[.,](\d{2})[.,](\d{2})\s*(?:ha|hectares?)\.?$/i.exec(s)
  if (dotted) return { ok: true, value: Number(dotted[1]) + Number(dotted[2]) / 100 + Number(dotted[3]) / 10000, step: 0.0001 }

  const m = /^([\d.,\s]+?)\s*(ha|hectares?|m²|m2|metros quadrados|alq\.?|alqueires?)?\.?(?:\s+(?:paulistas?|mineiros?|goianos?|baianos?))?$/i.exec(s)
  const n = m && parseDecimal(m[1]!, mark)
  if (!m || !n) return { ok: false, problem: 'unreadable' }
  const unit = (m[2] ?? 'ha').toLowerCase()
  if (unit.startsWith('alq')) {
    if (!alqueireHa) return { ok: false, problem: 'alqueire' }
    return { ok: true, value: n.value * alqueireHa, step: n.step * alqueireHa }
  }
  const factor = unit.startsWith('m') ? 1e-4 : 1
  return { ok: true, value: n.value * factor, step: n.step * factor }
}
