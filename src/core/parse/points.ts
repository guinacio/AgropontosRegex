import type { CoordinateOrder, Printed, RawReading, RawVertex } from '../model/types.ts'

const asPrinted = (text: string): Printed => ({ text, box: null, legible: 'clear' })

const isNumeric = (s: string) => /^[-+]?\s*(?:[NSEWOL]\s*)?\d[\d\s.,°º'’′"”″]*\s*[NSEWOL]?$/i.test(s)

/**
 * Splits on tab or semicolon when present, then on spaces, then on commas.
 * With spaces the last two words are the coordinates and the rest is the name.
 */
function cells(line: string): string[] {
  if (/[\t;]/.test(line)) return line.split(/[\t;]/).map((c) => c.trim())
  const words = line.trim().split(/\s+/)
  if (words.length === 1 || words.some((w) => w.endsWith(','))) return line.split(',').map((c) => c.trim())
  return words.length > 3 ? [words.slice(0, -2).join(' '), ...words.slice(-2)] : words
}

export type PastedPoints = { reading: RawReading; count: number; skipped: string[] }

/** Points typed or pasted by hand: one per line, an optional name and two coordinates in either order. */
export function readPoints(text: string): PastedPoints {
  const vertices: RawVertex[] = []
  const skipped: string[] = []
  let order: CoordinateOrder | null = null
  const lines = text.split(/\r?\n/).filter((l) => l.trim())
  lines.forEach((line, index) => {
    const parts = cells(line).filter((c) => c !== '')
    const heads = parts.map((p) => p.toLowerCase())
    if (index === 0 && parts.every((p) => !/\d/.test(p))) {
      const at = (...names: string[]) => heads.findIndex((h) => names.includes(h))
      const [e, n] = [at('e', 'x', 'este', 'leste'), at('n', 'y', 'norte')]
      const [lon, lat] = [at('long', 'lon', 'longitude'), at('lat', 'latitude')]
      if (e >= 0 && n >= 0) order = e < n ? 'EN' : 'NE'
      else if (lon >= 0 && lat >= 0) order = lon < lat ? 'LONLAT' : 'LATLON'
      return
    }
    const named = parts.length >= 3 || (parts.length === 2 && !isNumeric(parts[0]!))
    const [label, first, second] = named ? [parts[0]!, parts[1], parts[2]] : [String(vertices.length + 1), parts[0], parts[1]]
    if (!first || !second || !isNumeric(first) || !isNumeric(second)) {
      skipped.push(line.trim())
      return
    }
    vertices.push({ label: asPrinted(label!), first: asPrinted(first), second: asPrinted(second), order: null, altitude: null })
  })
  for (const v of vertices) v.order = order
  return {
    count: vertices.length,
    skipped,
    reading: { vertices, legs: [], datum: null, meridianOrZone: null, area: null, perimeter: null, calculationNote: null, returnsToStart: true },
  }
}
