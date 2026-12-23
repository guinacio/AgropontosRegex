import type { Leg, Parcel, ParcelMode, Printed, Value, Vertex } from './types.ts'

export const num = (v: Value | null | undefined): number | null => v?.value ?? null

export const hasPosition = (v: Vertex): boolean => num(v.a) !== null && num(v.b) !== null
export const isMeasured = (l: Leg): boolean => num(l.bearing) !== null && num(l.distance) !== null

/** Coordinates when at least half the vertices bring their own, a traverse otherwise. */
export function modeOf(vertices: Vertex[]): ParcelMode {
  const placed = vertices.filter((v) => v.a !== null && v.b !== null).length
  if (placed === 0) return 'unanchored'
  return placed * 2 >= vertices.length && placed >= 2 ? 'coordinates' : 'anchored'
}

/** Largest printed step of a set of values, or 0 when there are none. */
export const coarsest = (values: (Value | null)[]) => values.reduce((s, v) => Math.max(s, v?.value != null ? v.step : 0), 0)

export type Slot = { vertexId: string; field: 'label' | 'a' | 'b' | 'altitude' | 'bearing' | 'distance'; value: Value }

/** Every number in the table, with where it sits. Leg values belong to the vertex the leg leaves. */
export function slots(parcel: Parcel): Slot[] {
  const out: Slot[] = []
  parcel.vertices.forEach((v, i) => {
    const leg = parcel.legs[i]
    for (const field of ['a', 'b', 'altitude'] as const) if (v[field]) out.push({ vertexId: v.id, field, value: v[field] })
    for (const field of ['bearing', 'distance'] as const) if (leg?.[field]) out.push({ vertexId: v.id, field, value: leg[field] })
  })
  return out
}

export const legible = (p: Printed | null) => p === null || p.legible === 'clear'
