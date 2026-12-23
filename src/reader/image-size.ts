/** Limits of the high-resolution models. Inside them an image is not resized, so pixel boxes stay true. */
const MAX_EDGE = 2576
const MAX_PATCHES = 4784
const PATCH = 28

const fits = (w: number, h: number) =>
  Math.ceil(w / PATCH) * PATCH <= MAX_EDGE && Math.ceil(h / PATCH) * PATCH <= MAX_EDGE && Math.ceil(w / PATCH) * Math.ceil(h / PATCH) <= MAX_PATCHES

/** The largest size with this shape that a model takes as it is, never above `limitWidth`. */
export function pageSize(aspect: number, limitWidth = Infinity): { width: number; height: number } {
  let low = 1
  let high = Math.min(MAX_EDGE, Math.floor(limitWidth)) + 1
  while (low + 1 < high) {
    const mid = (low + high) >> 1
    if (fits(mid, Math.max(1, Math.round(mid * aspect)))) low = mid
    else high = mid
  }
  return { width: low, height: Math.max(1, Math.round(low * aspect)) }
}
