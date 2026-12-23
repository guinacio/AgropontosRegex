import type { Finding } from '../model/types.ts'
import { slots } from '../model/values.ts'
import type { Check } from './context.ts'

const digits = (s: string) => s.replace(/\D/g, '')

/** Numbers the reader was unsure of, or that the PDF's own text layer does not contain. */
export const legibility: Check = ({ parcel, facts }) => {
  const layers = Object.values(facts.textLayer).map(digits)
  const whole = layers.join('')
  const details: Finding[] = []
  const all = slots(parcel)
  for (const s of all) {
    const { source, edited, value } = s.value
    if (!source || edited || value === null) continue
    const label = parcel.vertices.find((v) => v.id === s.vertexId)!.label
    const values = { label, field: s.field, text: source.text }
    if (source.legible !== 'clear') {
      details.push({ check: 'legibility', level: 'attention', vertexIds: [s.vertexId], messageKey: 'legibility.doubtful', values })
      continue
    }
    const own = source.box ? digits(facts.textLayer[source.box.page] ?? '') : whole
    const wanted = digits(source.text)
    if (own.length > 40 && wanted.length >= 4 && !own.includes(wanted)) {
      details.push({ check: 'legibility', level: 'attention', vertexIds: [s.vertexId], messageKey: 'legibility.textLayer', values })
    }
  }
  if (!details.length) return [{ check: 'legibility', level: all.length ? 'ok' : 'not-applicable', vertexIds: [], messageKey: !all.length ? 'legibility.none' : whole.length > 40 ? 'legibility.okText' : 'legibility.ok', values: {} }]
  return [{ check: 'legibility', level: 'attention', vertexIds: [...new Set(details.flatMap((d) => d.vertexIds))], messageKey: 'legibility.fail', values: { count: details.length } }, ...details]
}
