import type { Crs, Leg, Parcel, Vertex } from '../model/types.ts'
import { hasPosition, isMeasured, num } from '../model/values.ts'
import { fromLonLat, gridFor, isPlaceable, toLonLat, type LonLat } from './crs.ts'
import { localPlane, meanPoint, type Geodetic } from './local.ts'
import { perimeter, signedArea, step, type XY } from './plane.ts'

/**
 * Where every vertex falls, in metres on the drawing plane: the UTM grid for UTM documents,
 * a local plane for latitude and longitude, and an arbitrary origin when nothing is anchored.
 */
export type Layout = {
  points: (XY | null)[]
  /** True where the position came from bearings and distances, not from printed coordinates. */
  derived: boolean[]
  lonLat: (LonLat | null)[]
  /** Legs with no usable bearing or distance, drawn as a straight line between known points. */
  assumedLegs: number[]
  /** For traverses only: how far the last leg ends from the first vertex. */
  gap: XY | null
}

const RAW: Crs = { datum: 'SIRGAS2000', kind: 'geographic' }

export const altitudeOf = (vertices: Vertex[]) => {
  const known = vertices.flatMap((v) => (num(v.altitude) === null ? [] : [num(v.altitude)!]))
  const mean = known.length ? known.reduce((a, b) => a + b, 0) / known.length : 0
  return (v: Vertex) => num(v.altitude) ?? mean
}

/** Longitude and latitude of a vertex that has coordinates, or null when the reference is unusable. */
export function geodeticOf(parcel: Parcel, v: Vertex, height = altitudeOf(parcel.vertices)): Geodetic | null {
  if (!hasPosition(v) || !isPlaceable(parcel.crs)) return null
  return { ...toLonLat(parcel.crs, { x: num(v.a)!, y: num(v.b)! }), h: height(v) }
}

/** `to` places a printed coordinate, `from` a longitude and latitude, and `back` goes from the drawing to the ground. */
function drawingPlane(parcel: Parcel) {
  const placeable = isPlaceable(parcel.crs)
  if (parcel.crs.kind === 'utm') {
    return {
      to: (v: Vertex): XY => ({ x: num(v.a)!, y: num(v.b)! }),
      from: (p: LonLat): XY => fromLonLat(parcel.crs, p),
      back: (p: XY) => (placeable ? toLonLat(parcel.crs, p) : null),
    }
  }
  const height = altitudeOf(parcel.vertices)
  const crs = placeable ? parcel.crs : RAW
  const at = (v: Vertex): Geodetic => ({ ...toLonLat(crs, { x: num(v.a)!, y: num(v.b)! }), h: height(v) })
  const origin = meanPoint(parcel.vertices.filter(hasPosition).map(at))
  const plane = localPlane(origin)
  return {
    to: (v: Vertex) => plane.toPlane(at(v)),
    from: (p: LonLat) => plane.toPlane({ ...p, h: origin.h }),
    back: (p: XY) => (placeable ? plane.fromPlane(p) : null),
  }
}

/** Follows a bearing and a distance on the drawing, turning when the bearing uses another north. */
function walker(parcel: Parcel, plane: ReturnType<typeof drawingPlane>) {
  const { crs, bearingKind, mode } = parcel
  // Without a position there is no way to tell one north from another.
  if (mode === 'unanchored' || !isPlaceable(crs)) return step
  if (crs.kind === 'utm' && bearingKind === 'geodetic') {
    return (p: XY, az: number, d: number): XY => plane.from(localPlane({ ...plane.back(p)!, h: 0 }).fromPlane(step({ x: 0, y: 0 }, az, d)))
  }
  if (crs.kind === 'geographic' && bearingKind === 'plane') {
    return (p: XY, az: number, d: number): XY => {
      const start = plane.back(p)!
      const grid = gridFor(start)
      return plane.from(toLonLat(grid, step(fromLonLat(grid, start), az, d)))
    }
  }
  return step
}

export function layout(parcel: Parcel): Layout {
  const { vertices, legs, mode } = parcel
  const n = vertices.length
  const plane = drawingPlane(parcel)
  const walk = walker(parcel, plane)
  const points: (XY | null)[] = vertices.map((v) => (hasPosition(v) ? plane.to(v) : null))
  const derived = points.map((p) => p === null)
  if (mode === 'unanchored' && n > 0 && legs.some(isMeasured)) points[0] = { x: 0, y: 0 }

  const go = (from: XY, leg: Leg, back: boolean) => walk(from, num(leg.bearing)! + (back ? 180 : 0), num(leg.distance)!)
  for (let k = 0; k < 2 * n; k++) {
    const i = k % n
    const next = (i + 1) % n
    if (points[i] && !points[next] && isMeasured(legs[i]!)) points[next] = go(points[i]!, legs[i]!, false)
  }
  for (let k = 2 * n - 1; k >= 0; k--) {
    const i = k % n
    const next = (i + 1) % n
    if (points[next] && !points[i] && isMeasured(legs[i]!)) points[i] = go(points[next]!, legs[i]!, true)
  }

  let gap: XY | null = null
  if (mode !== 'coordinates' && n > 2 && legs.every(isMeasured)) {
    const start = Math.max(0, vertices.findIndex(hasPosition))
    const origin = points[start]
    if (origin) {
      let p = origin
      for (let k = 0; k < n; k++) p = go(p, legs[(start + k) % n]!, false)
      gap = { x: p.x - origin.x, y: p.y - origin.y }
    }
  }

  return {
    points,
    derived,
    lonLat: points.map((p) => (p && mode !== 'unanchored' ? plane.back(p) : null)),
    assumedLegs: legs.flatMap((l, i) => (!isMeasured(l) && points[i] && points[(i + 1) % n] && (derived[i] || derived[(i + 1) % n]) ? [i] : [])),
    gap,
  }
}

export type Measures = { perimeterM: number | null; localHa: number | null; utmHa: number | null }

/** Perimeter and area by both methods. INCRA uses the local plane, older documents the UTM grid. */
export function measures(parcel: Parcel, l: Layout): Measures {
  if (l.points.length < 3 || l.points.some((p) => p === null)) return { perimeterM: null, localHa: null, utmHa: null }
  const ring = l.points as XY[]
  const onDrawing = Math.abs(signedArea(ring)) / 1e4
  if (l.lonLat.some((p) => p === null)) return { perimeterM: perimeter(ring), localHa: onDrawing, utmHa: onDrawing }
  const height = altitudeOf(parcel.vertices)
  const geo = (l.lonLat as LonLat[]).map((p, i) => ({ ...p, h: height(parcel.vertices[i]!) }))
  const local = localPlane(meanPoint(geo))
  const grid = gridFor(geo[0]!)
  const utm = parcel.crs.kind === 'utm' ? ring : geo.map((p) => fromLonLat(grid, p))
  return {
    perimeterM: perimeter(ring),
    localHa: Math.abs(signedArea(geo.map((p) => local.toPlane(p)))) / 1e4,
    utmHa: Math.abs(signedArea(utm)) / 1e4,
  }
}
