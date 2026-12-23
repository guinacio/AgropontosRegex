import type { Finding } from '../model/types.ts'
import { distance } from '../geo/plane.ts'
import { layout } from '../geo/layout.ts'
import { suggestionKey, type Check } from './context.ts'
import { fieldReader, suggestDigit, withField } from './suggest.ts'
import { legFails } from './legs.ts'

/** Bearings and distances the coordinates give, against the ones printed. */
export const segments: Check = ({ parcel, legs, facts, layout: now }) => {
  const comparable = legs.filter((l) => l.bearingOk !== null || l.distanceOk !== null)
  if (comparable.length === 0) {
    return [{ check: 'segments', level: 'not-applicable', vertexIds: [], messageKey: 'segments.none', values: {} }]
  }
  const failed = legs.filter(legFails)
  if (failed.length === 0) {
    const partial = comparable.length < legs.length || comparable.some((l) => l.bearingOk === null || l.distanceOk === null)
    return [{ check: 'segments', level: 'ok', vertexIds: [], messageKey: partial ? 'segments.okPartial' : 'segments.ok', values: { compared: comparable.length, total: legs.length } }]
  }

  const n = parcel.vertices.length
  const bad = new Set(failed.map((l) => l.index))
  const shared = parcel.vertices.flatMap((_, i) => (bad.has(i) && bad.has((i - 1 + n) % n) ? [i] : []))
  const details: Finding[] = shared.map((i): Finding => {
    const v = parcel.vertices[i]!
    const s = suggestDigit(parcel, i, facts.mark)
    const base = { check: 'segments' as const, level: 'error' as const, vertexIds: [v.id] }
    if (!s || facts.dismissed.includes(suggestionKey(s))) return { ...base, messageKey: 'segments.vertex', values: { label: v.label } }
    const moved = layout(withField(parcel, v.id, s.field, { ...v[s.field]!, ...fieldReader(parcel, s.field, facts.mark)(s.text)! }))
    return {
      ...base,
      messageKey: 'segments.suggestion',
      values: { label: v.label, text: s.text, offsetM: distance(moved.points[i]!, now.points[i]!) },
      suggestion: s,
    }
  })
  const explained = new Set(shared.flatMap((i) => [i, (i - 1 + n) % n]))
  for (const l of failed) {
    if (explained.has(l.index)) continue
    const [p, q] = [parcel.vertices[l.index]!, parcel.vertices[(l.index + 1) % n]!]
    details.push({ check: 'segments', level: 'error', vertexIds: [p.id, q.id], messageKey: 'segments.leg', values: { from: p.label, to: q.label } })
  }
  const involved = [...new Set(details.flatMap((d) => d.vertexIds))]
  return [{ check: 'segments', level: 'error', vertexIds: involved, messageKey: 'segments.fail', values: { failed: failed.length, total: legs.length } }, ...details]
}
