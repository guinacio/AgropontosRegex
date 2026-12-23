export type XY = { x: number; y: number }

const RAD = Math.PI / 180

export const distance = (p: XY, q: XY) => Math.hypot(q.x - p.x, q.y - p.y)

/** Degrees clockwise from north. */
export const azimuth = (p: XY, q: XY) => {
  const a = Math.atan2(q.x - p.x, q.y - p.y) / RAD
  return a < 0 ? a + 360 : a
}

export const step = (p: XY, azimuthDeg: number, dist: number): XY => ({
  x: p.x + dist * Math.sin(azimuthDeg * RAD),
  y: p.y + dist * Math.cos(azimuthDeg * RAD),
})

/** Signed difference a - b, from -180 to 180. */
export const angleDiff = (a: number, b: number) => ((((a - b) % 360) + 540) % 360) - 180

/** Gauss formula. Positive when the ring runs counterclockwise. */
export function signedArea(ring: XY[]): number {
  const o = ring[0]
  if (!o) return 0
  let sum = 0
  for (let i = 0; i < ring.length; i++) {
    const p = ring[i]!
    const q = ring[(i + 1) % ring.length]!
    sum += (p.x - o.x) * (q.y - o.y) - (q.x - o.x) * (p.y - o.y)
  }
  return sum / 2
}

export const perimeter = (ring: XY[]) => ring.reduce((sum, p, i) => sum + distance(p, ring[(i + 1) % ring.length]!), 0)

export function centroid(ring: XY[]): XY {
  const o = ring[0]!
  const a = signedArea(ring)
  if (Math.abs(a) < 1e-9) {
    return { x: ring.reduce((s, p) => s + p.x, 0) / ring.length, y: ring.reduce((s, p) => s + p.y, 0) / ring.length }
  }
  let x = 0
  let y = 0
  for (let i = 0; i < ring.length; i++) {
    const p = ring[i]!
    const q = ring[(i + 1) % ring.length]!
    const k = (p.x - o.x) * (q.y - o.y) - (q.x - o.x) * (p.y - o.y)
    x += (p.x + q.x - 2 * o.x) * k
    y += (p.y + q.y - 2 * o.y) * k
  }
  return { x: o.x + x / (6 * a), y: o.y + y / (6 * a) }
}

const cross = (o: XY, p: XY, q: XY) => (p.x - o.x) * (q.y - o.y) - (p.y - o.y) * (q.x - o.x)

function touch(p1: XY, p2: XY, q1: XY, q2: XY): boolean {
  const d1 = cross(q1, q2, p1)
  const d2 = cross(q1, q2, p2)
  const d3 = cross(p1, p2, q1)
  const d4 = cross(p1, p2, q2)
  return d1 * d2 < 0 && d3 * d4 < 0
}

/** Pairs of sides that cross, by the index of the vertex each side leaves. */
export function crossings(ring: XY[]): [number, number][] {
  const out: [number, number][] = []
  const n = ring.length
  for (let i = 0; i < n; i++) {
    for (let j = i + 2; j < n; j++) {
      if (i === 0 && j === n - 1) continue
      if (touch(ring[i]!, ring[(i + 1) % n]!, ring[j]!, ring[(j + 1) % n]!)) out.push([i, j])
    }
  }
  return out
}
