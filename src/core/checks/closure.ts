import { num } from '../model/values.ts'
import type { Check, CheckInput } from './context.ts'

const RAD = Math.PI / 180
export const SMALL_RATIO = 1000

/** How far a traverse ends from its start, beside what rounding alone could add up to. */
export function closing({ parcel, layout }: Pick<CheckInput, 'parcel' | 'layout'>) {
  if (!layout.gap) return null
  const gap = Math.hypot(layout.gap.x, layout.gap.y)
  const total = parcel.legs.reduce((s, l) => s + num(l.distance)!, 0)
  // Each leg may be off along and across its line.
  const allowed = Math.sqrt(
    parcel.legs.reduce((s, l) => {
      const along = l.distance!.step / 2
      const across = num(l.distance)! * Math.sin((Math.min(l.bearing!.step, 90) / 2) * RAD)
      return s + along ** 2 + across ** 2
    }, 0),
  )
  const level: 'ok' | 'attention' | 'error' = gap <= allowed + 0.005 ? 'ok' : total / gap >= SMALL_RATIO ? 'attention' : 'error'
  return { gap, total, level }
}

export const closure: Check = ({ parcel, layout }) => {
  const first = parcel.vertices[0]
  const make = (level: 'ok' | 'attention' | 'error' | 'not-applicable', messageKey: string, values = {}) => [
    { check: 'closure' as const, level, vertexIds: level === 'error' && first ? [first.id] : [], messageKey, values },
  ]
  if (!first || parcel.vertices.length < 3) return make('not-applicable', 'closure.incomplete')
  if (parcel.mode === 'coordinates') {
    const last = parcel.vertices.at(-1)!
    if (last.label === first.label) return make('attention', 'closure.moved', { label: first.label })
    return parcel.returnsToStart ? make('ok', 'closure.returns', { label: first.label }) : make('attention', 'closure.open', { label: first.label })
  }
  const end = closing({ parcel, layout })
  if (!end) return make('not-applicable', layout.assumedLegs.length === 1 ? 'closure.assumed' : 'closure.incomplete')

  const { gap, total, level } = end
  return make(level, level === 'ok' ? 'closure.closes' : 'closure.gap', { gap, ratio: gap > 0 ? Math.round(total / gap) : 0, label: first.label })
}
