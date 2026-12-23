import type { Crs, Parcel, Vertex } from '../model/types.ts'
import { coarsest, hasPosition, num } from '../model/values.ts'
import { altitudeOf, geodeticOf } from '../geo/layout.ts'
import { fromLonLat, gridFor } from '../geo/crs.ts'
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

/** `grid` is the UTM grid the coordinates are compared on. */
function measure(parcel: Parcel, p: Vertex, q: Vertex, frame: Frame, height: (v: Vertex) => number, grid: Crs | null) {
  if (frame === 'grid' && parcel.crs.kind === 'utm') {
    const [s, t] = [{ x: num(p.a)!, y: num(p.b)! }, { x: num(q.a)!, y: num(q.b)! }]
    return { bearing: azimuth(s, t), distance: distance(s, t) }
  }
  const [s, t] = [geodeticOf(parcel, p, height), geodeticOf(parcel, q, height)]
  if (!s || !t) return null
  if (frame === 'grid') {
    if (!grid) return null
    const [u, v] = [fromLonLat(grid, s), fromLonLat(grid, t)]
    return { bearing: azimuth(u, v), distance: distance(u, v) }
  }
  const o = { x: 0, y: 0 }
  const e = localPlane(s).toPlane(t)
  return { bearing: azimuth(o, e), distance: distance(o, e) }
}

/** Printed resolution of the coordinates of these vertices, in metres on the ground. */
export function coordinateStep(parcel: Parcel, ...vertices: Vertex[]): number {
  const s = coarsest(vertices.flatMap((v) => [v.a, v.b]))
  return parcel.crs.kind === 'geographic' ? s * 111_320 : s
}

function compareIn(parcel: Parcel, frame: Frame): LegComparison[] {
  const height = altitudeOf(parcel.vertices)
  const n = parcel.vertices.length
  const placed = parcel.crs.kind === 'geographic' ? parcel.vertices.find(hasPosition) : undefined
  const at = placed ? geodeticOf(parcel, placed, height) : null
  const grid = at && gridFor(at)
  return parcel.legs.map((leg, index) => {
    const p = parcel.vertices[index]!
    const q = parcel.vertices[(index + 1) % n]!
    const m = hasPosition(p) && hasPosition(q) && n > 1 ? measure(parcel, p, q, frame, height, grid) : null
    if (!m) return { index, bearing: null, distance: null, bearingOk: null, distanceOk: null }
    // Only the two ends of this leg count: a coarse number elsewhere must not excuse it.
    const noise = Math.SQRT2 * coordinateStep(parcel, p, q)
    // Coordinates this coarse would agree with almost anything, so they prove nothing.
    if (noise > m.distance / 4) return { index, ...m, bearingOk: null, distanceOk: null }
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

const wrongDistances = (cs: LegComparison[]) => cs.filter((c) => c.distanceOk === false).length

function compareOnGrid(parcel: Parcel): LegComparison[] {
  const grid = compareIn(parcel, 'grid')
  if (parcel.crs.kind === 'utm' || wrongDistances(grid) === 0) return grid
  // Grid bearings beside latitude and longitude do not say whether the lengths are grid ones too.
  const ground = compareIn(parcel, 'geodetic')
  return wrongDistances(ground) < wrongDistances(grid) ? grid.map((c, i) => ({ ...c, distance: ground[i]!.distance, distanceOk: ground[i]!.distanceOk })) : grid
}
const compareOnGround = (parcel: Parcel) => compareIn(parcel, 'geodetic')

/**
 * Printed bearings and distances against the ones the coordinates give.
 * When a document does not say which north it uses, the one that fits better is taken.
 */
export function compareLegs(parcel: Parcel): LegComparison[] {
  if (parcel.bearingKind === 'geodetic') return compareOnGround(parcel)
  if (parcel.bearingKind === 'plane') return compareOnGrid(parcel)
  const [usual, other] = parcel.crs.kind === 'geographic' ? [compareOnGround, compareOnGrid] : [compareOnGrid, compareOnGround]
  const first = usual(parcel)
  if (failures(first) === 0) return first
  const second = other(parcel)
  const comparable = (cs: LegComparison[]) => cs.filter((c) => c.distance !== null).length
  return comparable(second) === comparable(first) && failures(second) < failures(first) ? second : first
}
