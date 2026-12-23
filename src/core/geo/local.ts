import type { LonLat } from './crs.ts'
import type { XY } from './plane.ts'

const A = 6378137
const F = 1 / 298.257222101
const E2 = F * (2 - F)
const RAD = Math.PI / 180

export type Geodetic = LonLat & { h: number }

function ecef({ lon, lat, h }: Geodetic): [number, number, number] {
  const sin = Math.sin(lat * RAD)
  const cos = Math.cos(lat * RAD)
  const n = A / Math.sqrt(1 - E2 * sin * sin)
  return [(n + h) * cos * Math.cos(lon * RAD), (n + h) * cos * Math.sin(lon * RAD), (n * (1 - E2) + h) * sin]
}

export function localPlane(origin: Geodetic) {
  const o = ecef(origin)
  const [sl, cl] = [Math.sin(origin.lon * RAD), Math.cos(origin.lon * RAD)]
  const [sp, cp] = [Math.sin(origin.lat * RAD), Math.cos(origin.lat * RAD)]
  return {
    /** East and north, in metres, on the plane tangent at the origin. */
    toPlane(p: Geodetic): XY {
      const q = ecef(p)
      const [dx, dy, dz] = [q[0] - o[0], q[1] - o[1], q[2] - o[2]]
      return { x: -sl * dx + cl * dy, y: -sp * cl * dx - sp * sl * dy + cp * dz }
    },
    /** Inverse for points at the origin's altitude. */
    fromPlane(p: XY): LonLat {
      let lon = origin.lon
      let lat = origin.lat
      const m = 111_320
      for (let i = 0; i < 12; i++) {
        const q = this.toPlane({ lon, lat, h: origin.h })
        lon += (p.x - q.x) / (m * cp)
        lat += (p.y - q.y) / m
      }
      return { lon, lat }
    },
  }
}

export function meanPoint(points: Geodetic[]): Geodetic {
  const n = points.length || 1
  const sum = points.reduce((s, p) => ({ lon: s.lon + p.lon, lat: s.lat + p.lat, h: s.h + p.h }), { lon: 0, lat: 0, h: 0 })
  return { lon: sum.lon / n, lat: sum.lat / n, h: sum.h / n }
}
