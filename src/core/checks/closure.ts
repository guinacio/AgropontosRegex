import { num } from '../model/values.ts'
import type { Check } from './context.ts'

const RAD = Math.PI / 180
export const SMALL_RATIO = 1000

export const closure: Check = ({ parcel, layout }) => {
  const first = parcel.vertices[0]
  const make = (level: 'ok' | 'attention' | 'error' | 'not-applicable', messageKey: string, values = {}) => [
    { check: 'closure' as const, level, vertexIds: level === 'error' && first ? [first.id] : [], messageKey, values },
  ]
  if (!first || parcel.vertices.length < 3) return make('not-applicable', 'closure.incomplete')
  if (parcel.mode === 'coordinates') {
    return parcel.returnsToStart ? make('ok', 'closure.returns', { label: first.label }) : make('attention', 'closure.open', { label: first.label })
  }
  if (!layout.gap) return make('not-applicable', layout.assumedLegs.length === 1 ? 'closure.assumed' : 'closure.incomplete')

  const gap = Math.hypot(layout.gap.x, layout.gap.y)
  const total = parcel.legs.reduce((s, l) => s + num(l.distance)!, 0)
  // What rounding alone could add up to: each leg may be off along and across its line.
  const allowed = Math.sqrt(
    parcel.legs.reduce((s, l) => {
      const along = l.distance!.step / 2
      const across = num(l.distance)! * Math.sin((Math.min(l.bearing!.step, 90) / 2) * RAD)
      return s + along ** 2 + across ** 2
    }, 0),
  )
  const values = { gap, ratio: gap > 0 ? Math.round(total / gap) : 0, label: first.label }
  if (gap <= allowed + 0.005) return make('ok', 'closure.closes', values)
  return make(total / gap >= SMALL_RATIO ? 'attention' : 'error', 'closure.gap', values)
}
