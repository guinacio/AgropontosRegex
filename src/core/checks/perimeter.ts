import { num } from '../model/values.ts'
import { COARSE } from './area.ts'
import type { Check } from './context.ts'
import { coordinateStep } from './legs.ts'

export const perimeter: Check = ({ parcel, layout, measures, legs }) => {
  const stated = parcel.statedPerimeterM?.value ?? null
  const one = (level: 'ok' | 'attention' | 'not-applicable', messageKey: string, values = {}) => [
    { check: 'perimeter' as const, level, vertexIds: [], messageKey, values },
  ]
  if (measures.perimeterM === null) return one('not-applicable', 'perimeter.incomplete')
  // A traverse adds up the lengths it prints. With coordinates, the lengths come from them:
  // geodetic for latitude and longitude, on the grid for UTM.
  const printed = parcel.mode !== 'coordinates' && !layout.assumedLegs.length && parcel.legs.every((l) => num(l.distance) !== null)
  const calculated = printed
    ? parcel.legs.reduce((s, l) => s + num(l.distance)!, 0)
    : legs.every((l) => l.distance !== null)
      ? legs.reduce((s, l) => s + l.distance!, 0)
      : measures.perimeterM
  if (stated === null) return one('not-applicable', 'perimeter.notStated', { calculated })
  if (layout.assumedLegs.length) return one('not-applicable', 'perimeter.assumed', { calculated, stated })
  const n = parcel.vertices.length
  const rounding = parcel.legs.reduce((s, l, i) => {
    const ends = printed ? 0 : Math.SQRT2 * coordinateStep(parcel, parcel.vertices[i]!, parcel.vertices[(i + 1) % n]!)
    return s + Math.max(ends, l.distance?.step ?? 0) / 2
  }, 0)
  if (rounding > stated * COARSE) return one('not-applicable', 'perimeter.coarse', { calculated, stated })
  const allowed = parcel.statedPerimeterM!.step / 2 + rounding
  return Math.abs(calculated - stated) <= allowed + 1e-6
    ? one('ok', 'perimeter.ok', { calculated, stated })
    : one('attention', 'perimeter.differs', { calculated, stated })
}
