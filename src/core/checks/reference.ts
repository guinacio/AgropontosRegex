import { inBrazil, isPlaceable } from '../geo/crs.ts'
import { meridianOfZone, parseZone } from '../parse/reference.ts'
import type { Check } from './context.ts'

export const reference: Check = ({ parcel, layout, facts }) => {
  const { crs } = parcel
  const make = (level: 'ok' | 'error' | 'not-applicable', messageKey: string, values: Record<string, string | number> = {}, vertexIds: string[] = []) => [
    { check: 'reference' as const, level, vertexIds, messageKey, values },
  ]
  if (parcel.mode === 'unanchored') return make('not-applicable', 'reference.unanchored')
  if (crs.datum === 'UNKNOWN') return make('error', 'reference.datumMissing')
  if (crs.datum === 'UNSUPPORTED') return make('error', 'reference.datumUnsupported')
  if (!isPlaceable(crs)) return make('error', 'reference.zoneMissing')

  const printed = facts.meridianOrZone && crs.kind === 'utm' && !facts.zoneConfirmed ? parseZone(facts.meridianOrZone.text) : null
  if (printed?.conflict) {
    return make('error', 'reference.zoneConflict', { zone: crs.zone!, meridian: Math.abs(printed.meridian!), expected: Math.abs(meridianOfZone(crs.zone!)) })
  }
  const outside = parcel.vertices.filter((_, i) => layout.lonLat[i] && !inBrazil(layout.lonLat[i]!))
  if (outside.length) return make('error', 'reference.outside', { count: outside.length }, outside.map((v) => v.id))
  const values = { datum: crs.datum, ...(crs.kind === 'utm' && { zone: `${crs.zone}${crs.hemisphere}` }) }
  return make('ok', crs.datum === 'SAD69' ? 'reference.shifted' : crs.kind === 'utm' ? 'reference.utm' : 'reference.geographic', values)
}
