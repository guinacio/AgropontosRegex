import type { Finding } from '../model/types.ts'
import { crossings, distance, type XY } from '../geo/plane.ts'
import type { Check } from './context.ts'

export const crossing: Check = ({ parcel, layout }) => {
  const { vertices } = parcel
  if (vertices.length < 3 || layout.points.some((p) => p === null)) {
    return [{ check: 'crossing', level: 'not-applicable', vertexIds: [], messageKey: 'crossing.incomplete', values: {} }]
  }
  const ring = layout.points as XY[]
  const details: Finding[] = crossings(ring).map(([i, j]) => {
    const at = (k: number) => vertices[k % vertices.length]!
    return {
      check: 'crossing',
      level: 'error',
      vertexIds: [at(i).id, at(i + 1).id, at(j).id, at(j + 1).id],
      messageKey: 'crossing.lines',
      values: { p: at(i).label, q: at(i + 1).label, r: at(j).label, s: at(j + 1).label },
    }
  })
  for (let i = 0; i < ring.length; i++) {
    for (let j = i + 1; j < ring.length; j++) {
      if (distance(ring[i]!, ring[j]!) < 0.01) {
        details.push({ check: 'crossing', level: 'error', vertexIds: [vertices[i]!.id, vertices[j]!.id], messageKey: 'crossing.repeated', values: { p: vertices[i]!.label, q: vertices[j]!.label } })
      }
    }
  }
  if (!details.length) return [{ check: 'crossing', level: 'ok', vertexIds: [], messageKey: 'crossing.ok', values: {} }]
  return [{ check: 'crossing', level: 'error', vertexIds: [...new Set(details.flatMap((d) => d.vertexIds))], messageKey: 'crossing.fail', values: { count: details.length } }, ...details]
}
