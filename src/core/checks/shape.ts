import type { Finding, Value } from '../model/types.ts'
import { slots, type Slot } from '../model/values.ts'
import { parseBearing, parseGeographic, type AngleProblem } from '../parse/angle.ts'
import type { Check } from './context.ts'

const FAR = 50_000

const integerDigits = (v: Value) => String(Math.trunc(Math.abs(v.value!))).length
const decimals = (v: Value) => Math.round(-Math.log10(v.step))

function mode(xs: number[]): number | undefined {
  const count = new Map<number, number>()
  for (const x of xs) count.set(x, (count.get(x) ?? 0) + 1)
  return [...count].sort((p, q) => q[1] - p[1])[0]?.[0]
}

function problem(slot: Slot, geographic: boolean): AngleProblem {
  const text = slot.value.source?.text ?? ''
  if (slot.value.source?.legible === 'unreadable') return 'unreadable'
  const r = slot.field === 'bearing' ? parseBearing(text) : geographic && slot.field !== 'altitude' && slot.field !== 'distance' ? parseGeographic(text, slot.field === 'a' ? 'longitude' : 'latitude') : null
  return r && !r.ok ? r.problem : 'unreadable'
}

/** Numbers that cannot be what they claim: bad angles, missing digits, text that is not a number. */
export const shape: Check = ({ parcel }) => {
  const geographic = parcel.crs.kind === 'geographic'
  const all = slots(parcel)
  const label = (id: string) => parcel.vertices.find((v) => v.id === id)!.label
  const details: Finding[] = []

  for (const s of all) {
    if (s.value.value !== null) continue
    details.push({ check: 'shape', level: 'error', vertexIds: [s.vertexId], messageKey: `shape.${problem(s, geographic)}`, values: { label: label(s.vertexId), field: s.field, text: s.value.source?.text ?? '' } })
  }

  if (geographic) {
    for (const field of ['a', 'b'] as const) {
      const column = all.filter((s) => s.field === field && s.value.value !== null)
      if (column.length < 4) continue
      const usual = 10 ** (-mode(column.map((s) => Math.round(-Math.log10(s.value.step) * 10)))! / 10)
      for (const s of column) {
        if (s.value.step > usual * 2) details.push({ check: 'shape', level: 'attention', vertexIds: [s.vertexId], messageKey: 'shape.precision', values: { label: label(s.vertexId), field, text: s.value.source?.text ?? '' } })
      }
    }
  } else {
    for (const field of ['a', 'b'] as const) {
      const column = all.filter((s) => s.field === field && s.value.value !== null)
      if (column.length < 4) continue
      const digits = mode(column.map((s) => integerDigits(s.value)))!
      const places = mode(column.map((s) => decimals(s.value)))!
      const middle = column.map((s) => s.value.value!).sort((x, y) => x - y)[column.length >> 1]!
      for (const s of column) {
        const values = { label: label(s.vertexId), field, text: s.value.source?.text ?? '' }
        // 999.998 and 1.000.002 are neighbours, so digit count alone is not enough.
        if (integerDigits(s.value) !== digits && Math.abs(s.value.value! - middle) > FAR) {
          details.push({ check: 'shape', level: 'error', vertexIds: [s.vertexId], messageKey: 'shape.digits', values: { ...values, digits } })
        } else if (decimals(s.value) !== places && !s.value.edited) {
          details.push({ check: 'shape', level: 'attention', vertexIds: [s.vertexId], messageKey: 'shape.decimals', values: { ...values, places } })
        }
      }
    }
  }
  if (!details.length) return [{ check: 'shape', level: all.length ? 'ok' : 'not-applicable', vertexIds: [], messageKey: all.length ? 'shape.ok' : 'shape.none', values: { count: all.length } }]
  const level = details.some((d) => d.level === 'error') ? 'error' : 'attention'
  return [{ check: 'shape', level, vertexIds: [...new Set(details.flatMap((d) => d.vertexIds))], messageKey: 'shape.fail', values: { count: details.length } }, ...details]
}
