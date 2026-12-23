import type { XY } from '../../core/geo/plane.ts'

/** Metres to pixels. `k` is pixels per metre and `cx, cy` the metre point at the centre. */
export type View = { k: number; cx: number; cy: number }
export type Size = { width: number; height: number }

export function fitView(points: XY[], { width, height }: Size): View {
  if (!points.length || !width || !height) return { k: 1, cx: 0, cy: 0 }
  const [xs, ys] = [points.map((p) => p.x), points.map((p) => p.y)]
  const [x0, x1, y0, y1] = [Math.min(...xs), Math.max(...xs), Math.min(...ys), Math.max(...ys)]
  const [w, h] = [Math.max(x1 - x0, 1), Math.max(y1 - y0, 1)]
  return { k: Math.min(Math.max(40, width - 230) / w, Math.max(40, height - 104) / h), cx: (x0 + x1) / 2, cy: (y0 + y1) / 2 }
}

export const project = (v: View, s: Size) => (p: XY): XY => ({ x: s.width / 2 + (p.x - v.cx) * v.k, y: s.height / 2 - (p.y - v.cy) * v.k })

/** Zooms so that the point under the cursor stays there. */
export function zoomAt(v: View, s: Size, factor: number, at: XY = { x: s.width / 2, y: s.height / 2 }): View {
  const k = Math.min(200, Math.max(1e-4, v.k * factor))
  const [mx, my] = [v.cx + (at.x - s.width / 2) / v.k, v.cy - (at.y - s.height / 2) / v.k]
  return { k, cx: mx - (at.x - s.width / 2) / k, cy: my + (at.y - s.height / 2) / k }
}

/** 1, 2 or 5 times a power of ten, at least `min` metres. */
export function niceStep(min: number): number {
  const base = 10 ** Math.floor(Math.log10(min))
  return ([1, 2, 5, 10].find((m) => m * base >= min) ?? 10) * base
}
