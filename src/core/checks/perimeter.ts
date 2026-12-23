import { coarsest } from '../model/values.ts'
import type { Check } from './context.ts'
import { coordinateNoise } from './legs.ts'

export const perimeter: Check = ({ parcel, layout, measures, legs }) => {
  const stated = parcel.statedPerimeterM?.value ?? null
  const one = (level: 'ok' | 'attention' | 'not-applicable', messageKey: string, values = {}) => [
    { check: 'perimeter' as const, level, vertexIds: [], messageKey, values },
  ]
  if (measures.perimeterM === null) return one('not-applicable', 'perimeter.incomplete')
  // Geodetic lengths for latitude and longitude, grid lengths for UTM.
  const measured = legs.every((l) => l.distance !== null)
  const calculated = measured ? legs.reduce((s, l) => s + l.distance!, 0) : measures.perimeterM
  if (stated === null) return one('not-applicable', 'perimeter.notStated', { calculated })
  if (layout.assumedLegs.length) return one('not-applicable', 'perimeter.assumed', { calculated, stated })
  const n = legs.length
  const rounding = Math.max(coordinateNoise(parcel), coarsest(parcel.legs.map((l) => l.distance)))
  const gap = parcel.mode === 'coordinates' || !layout.gap ? 0 : Math.hypot(layout.gap.x, layout.gap.y)
  const allowed = parcel.statedPerimeterM!.step / 2 + (rounding * n) / 2 + gap
  return Math.abs(calculated - stated) <= allowed + 1e-6
    ? one('ok', 'perimeter.ok', { calculated, stated })
    : one('attention', 'perimeter.differs', { calculated, stated })
}
