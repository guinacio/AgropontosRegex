import type { XY } from '../geo/plane.ts'
import { crossings } from '../geo/plane.ts'
import { coordinateNoise } from './legs.ts'
import type { Check, CheckInput } from './context.ts'

/** Three standard deviations of the area when each printed coordinate is rounded, in hectares. */
function roundingHa({ parcel, layout }: CheckInput): number {
  const ring = layout.points as XY[]
  const n = ring.length
  const travelled = parcel.mode !== 'coordinates' && layout.gap ? Math.hypot(layout.gap.x, layout.gap.y) : 0
  const sigma = coordinateNoise(parcel) / Math.SQRT2 / Math.sqrt(12) + travelled / 2
  const sum = ring.reduce((s, _, i) => {
    const [p, q] = [ring[(i - 1 + n) % n]!, ring[(i + 1) % n]!]
    return s + ((q.x - p.x) ** 2 + (q.y - p.y) ** 2) / 4
  }, 0)
  return (3 * sigma * Math.sqrt(sum)) / 1e4
}

export const ATTENTION_LIMIT = 0.005

export const area: Check = (input) => {
  const { parcel, layout, measures } = input
  const stated = parcel.statedAreaHa?.value ?? null
  const one = (level: 'ok' | 'attention' | 'error' | 'not-applicable', messageKey: string, values = {}) => [
    { check: 'area' as const, level, vertexIds: [], messageKey, values },
  ]
  if (measures.localHa === null || measures.utmHa === null) return one('not-applicable', 'area.incomplete')
  if (crossings(layout.points as XY[]).length) return one('not-applicable', 'area.crossing')

  const options = parcel.areaMethod === 'local' ? [measures.localHa] : parcel.areaMethod === 'utm' ? [measures.utmHa] : [measures.utmHa, measures.localHa]
  const calculated = stated === null ? options[0]! : options.reduce((best, a) => (Math.abs(a - stated) < Math.abs(best - stated) ? a : best))
  const both = parcel.areaMethod === 'unknown' && Math.abs(measures.localHa - measures.utmHa) > 5e-5
  const values = { calculated, ...(stated !== null && { stated }), ...(both && { local: measures.localHa, utm: measures.utmHa }) }

  if (stated === null) {
    const text = parcel.statedAreaHa?.source?.text
    if (text && /alq/i.test(text)) return one('attention', 'area.alqueire', { ...values, text })
    return one('not-applicable', text ? 'area.unread' : 'area.notStated', { ...values, ...(text && { text }) })
  }
  // A straight line in place of a stream makes the area a guess, whether or not it happens to match.
  if (layout.assumedLegs.length) return one('not-applicable', 'area.assumed', values)
  const off = Math.abs(calculated - stated)
  if (off <= parcel.statedAreaHa!.step / 2 + roundingHa(input) + 1e-9) return one('ok', 'area.ok', values)
  return one(off <= stated * ATTENTION_LIMIT ? 'attention' : 'error', 'area.differs', { ...values, percent: (off / stated) * 100 })
}
