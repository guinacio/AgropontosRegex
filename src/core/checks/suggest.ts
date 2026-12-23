import type { NumberField, Parcel, Suggestion, Value } from '../model/types.ts'
import { readers } from '../parse/interpret.ts'
import type { DecimalMark } from '../parse/decimal.ts'
import { compareLegs, type LegComparison } from './legs.ts'

const fits = (c: LegComparison) => c.bearingOk !== false && c.distanceOk !== false && (c.bearingOk || c.distanceOk) === true

export function withField(parcel: Parcel, vertexId: string, field: NumberField, value: Value): Parcel {
  return { ...parcel, vertices: parcel.vertices.map((v) => (v.id === vertexId ? { ...v, [field]: value } : v)) }
}

export const fieldReader = (parcel: Parcel, field: NumberField, mark: DecimalMark) =>
  parcel.crs.kind === 'geographic' ? (field === 'a' ? readers.longitude : readers.latitude) : readers.metres(mark)

/**
 * Tries every single-digit change in the two coordinates of a vertex.
 * Returns one only when exactly one makes both neighbouring legs agree with the document.
 */
export function suggestDigit(parcel: Parcel, index: number, mark: DecimalMark): Suggestion | null {
  const n = parcel.vertices.length
  const vertex = parcel.vertices[index]!
  const found: Suggestion[] = []
  // Only this vertex and its neighbours matter, so the trial parcel is a triangle.
  const around = [(index - 1 + n) % n, index, (index + 1) % n]
  if (new Set(around).size < 3) return null
  const small: Parcel = { ...parcel, vertices: around.map((i) => parcel.vertices[i]!), legs: around.map((i) => parcel.legs[i]!) }
  for (const field of ['a', 'b'] as const) {
    const current = vertex[field]
    const text = current?.edited ? null : current?.source?.text
    if (!current || !text) continue
    const read = fieldReader(parcel, field, mark)
    for (let k = 0; k < text.length; k++) {
      if (!/\d/.test(text[k]!)) continue
      for (let digit = 0; digit <= 9; digit++) {
        if (String(digit) === text[k]) continue
        const candidate = text.slice(0, k) + digit + text.slice(k + 1)
        const r = read(candidate)
        if (!r) continue
        const trial = compareLegs(withField(small, vertex.id, field, { ...current, ...r }))
        if (fits(trial[0]!) && fits(trial[1]!)) {
          if (found.length) return null
          found.push({ vertexId: vertex.id, field, text: candidate })
        }
      }
    }
  }
  return found[0] ?? null
}
