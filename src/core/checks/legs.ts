import type { Parcel, Vertex } from '../model/types.ts'
import { coarsest, hasPosition, num } from '../model/values.ts'
import { altitudeOf, geodeticOf } from '../geo/layout.ts'
import { localPlane } from '../geo/local.ts'
import { angleDiff, azimuth, distance } from '../geo/plane.ts'

export type LegComparison = {
  index: number
  bearing: number | null
  distance: number | null
  /** Null when the document or the coordinates do not allow the comparison. */
  bearingOk: boolean | null
  distanceOk: boolean | null
}

const RAD = Math.PI / 180
type Frame = 'grid' | 'geodetic'

function measure(parcel: Parcel, p: Vertex, q: Vertex, frame: Frame, height: (v: Vertex) => number) {
  if (frame === 'grid') {
    const [s, t] = [{ x: num(p.a)!, y: num(p.b)! }, { x: num(q.a)!, y: num(q.b)! }]
    return { bearing: azimuth(s, t), distance: distance(s, t) }
  }
  const [s, t] = [geodeticOf(parcel, p, height), geodeticOf(parcel, q, height)]
  if (!s || !t) return null
  const o = { x: 0, y: 0 }
  const e = localPlane(s).toPlane(t)
  return { bearing: azimuth(o, e), distance: distance(o, e) }
}

/** Rounding of the printed coordinates, in metres on the ground, for the two ends of a leg together. */
export function coordinateNoise(parcel: Parcel): number {
  const s = coarsest(parcel.vertices.flatMap((v) => [v.a, v.b]))
  return Math.SQRT2 * (parcel.crs.kind === 'geographic' ? s * 111_320 : s)
}

function compareIn(parcel: Parcel, frame: Frame): LegComparison[] {
  const height = altitudeOf(parcel.vertices)
  const noise = coordinateNoise(parcel)
  const n = parcel.vertices.length
  return parcel.legs.map((leg, index) => {
    const p = parcel.vertices[index]!
    const q = parcel.vertices[(index + 1) % n]!
    const m = hasPosition(p) && hasPosition(q) && n > 1 ? measure(parcel, p, q, frame, height) : null
    if (!m) return { index, bearing: null, distance: null, bearingOk: null, distanceOk: null }
    const az = num(leg.bearing)
    const d = num(leg.distance)
    const turn = az === null ? 0 : Math.abs(angleDiff(m.bearing, az))
    const sideways = turn >= 90 ? m.distance : m.distance * Math.sin(turn * RAD)
    const allowed = az === null ? 0 : m.distance * Math.sin((Math.min(leg.bearing!.step, 90) / 2) * RAD) + noise
    return {
      index,
      ...m,
      bearingOk: az === null || parcel.bearingKind === 'magnetic' ? null : sideways <= allowed + 1e-6,
      distanceOk: d === null ? null : Math.abs(m.distance - d) <= leg.distance!.step / 2 + noise + 1e-6,
    }
  })
}

export const legFails = (c: LegComparison) => c.bearingOk === false || c.distanceOk === false
const failures = (cs: LegComparison[]) => cs.filter(legFails).length

/**
 * Printed bearings and distances against the ones the coordinates give.
 * When a UTM document does not say which north it uses, the one that fits better is taken.
 */
export function compareLegs(parcel: Parcel): LegComparison[] {
  if (parcel.crs.kind === 'geographic') return compareIn(parcel, 'geodetic')
  if (parcel.bearingKind === 'geodetic') return compareIn(parcel, 'geodetic')
  const grid = compareIn(parcel, 'grid')
  if (parcel.bearingKind === 'plane' || failures(grid) === 0) return grid
  const geodetic = compareIn(parcel, 'geodetic')
  const comparable = (cs: LegComparison[]) => cs.filter((c) => c.distance !== null).length
  return comparable(geodetic) === comparable(grid) && failures(geodetic) < failures(grid) ? geodetic : grid
}
