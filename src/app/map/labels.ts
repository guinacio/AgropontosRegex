import type { XY } from '../../core/geo/plane.ts'
import type { Size } from './view.ts'

export type Rect = { x: number; y: number; w: number; h: number }
export type Line = readonly [XY, XY]

export const overlap = (a: Rect, b: Rect) => Math.max(0, Math.min(a.x + a.w, b.x + b.w) - Math.max(a.x, b.x)) * Math.max(0, Math.min(a.y + a.h, b.y + b.h) - Math.max(a.y, b.y))

/** How much of a line runs inside a box, in pixels. */
export function lengthInside([p, q]: Line, r: Rect): number {
  let [t0, t1] = [0, 1]
  const [dx, dy] = [q.x - p.x, q.y - p.y]
  for (const [d, from, to] of [[dx, r.x - p.x, r.x + r.w - p.x], [dy, r.y - p.y, r.y + r.h - p.y]] as const) {
    if (d === 0) {
      if (from > 0 || to < 0) return 0
      continue
    }
    t0 = Math.max(t0, Math.min(from / d, to / d))
    t1 = Math.min(t1, Math.max(from / d, to / d))
  }
  return t1 > t0 ? (t1 - t0) * Math.hypot(dx, dy) : 0
}

/** The box of a text whose anchor is the middle of its baseline. */
export const textBox = (at: XY, width: number, size = 12): Rect => ({ x: at.x - width / 2 - 3, y: at.y - size, w: width + 6, h: size + 5 })

/**
 * Picks the first place that covers nothing, or the one that covers least.
 * Places are tried in order, so the nearest and most natural ones come first.
 */
export function placeLabel(places: XY[], width: number, taken: Rect[], lines: Line[], size: Size): XY {
  let best = places[0]!
  let least = Infinity
  for (const p of places) {
    const at = { x: Math.min(size.width - width / 2 - 8, Math.max(width / 2 + 8, p.x)), y: Math.min(size.height - 10, Math.max(16, p.y)) }
    const box = textBox(at, width)
    const cost = taken.reduce((s, r) => s + overlap(box, r), 0) + lines.reduce((s, l) => s + lengthInside(l, box) * 8, 0)
    if (cost === 0) return at
    if (cost < least) [best, least] = [at, cost]
  }
  return best
}
