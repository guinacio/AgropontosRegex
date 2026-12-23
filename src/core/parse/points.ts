import { MAX_TEXT, MAX_VERTICES } from '../model/schema.ts'
import type { CoordinateOrder, Printed, RawReading, RawVertex } from '../model/types.ts'
import { detectMark, parseDecimal } from './decimal.ts'

const asPrinted = (text: string): Printed => ({ text, box: null, legible: 'clear' })

const isNumeric = (s: string) => /^[-+]?\s*(?:[NSEWOL]\s*)?\d[\d\s.,°º'’′"”″]*\s*[NSEWOL]?$/i.test(s)

const letterOf = (s: string) => (/^\s*([NSEWOL])/i.exec(s) ?? /([NSEWOL])\s*$/i.exec(s))?.[1]?.toUpperCase()
const isNorthing = (s: string) => /[NS]/.test(letterOf(s) ?? '')

/** The order the axis letters give: "17°15' S; 44°50' O" is latitude first. */
function orderOf(first: string, second: string): CoordinateOrder | null {
  if (!letterOf(first) || !letterOf(second) || isNorthing(first) === isNorthing(second)) return null
  const bare = first.replace(/[NSEWOL\s]/gi, '')
  const degrees = /[°º]/.test(bare) || (parseDecimal(bare, detectMark([bare]))?.value ?? Infinity) <= 180
  return isNorthing(first) ? (degrees ? 'LATLON' : 'NE') : degrees ? 'LONLAT' : 'EN'
}

/**
 * Splits on tab or semicolon when present, then on spaces, then on commas.
 * With spaces the last two words are the coordinates and the rest is the name.
 * Null when commas could be either separators or decimals.
 */
function cells(line: string): string[] | null {
  if (/[\t;]/.test(line)) return line.split(/[\t;]/).map((c) => c.trim())
  const words = line.trim().split(/\s+/)
  if (words.length > 1 && !words.some((w) => w.endsWith(','))) return words.length > 3 ? [words.slice(0, -2).join(' '), ...words.slice(-2)] : words
  const spaced = line.trim().split(/,\s+/)
  if (spaced.length > 1 && spaced.slice(-2).every(isNumeric)) return spaced
  const parts = line.split(',').map((c) => c.trim())
  // The two cells that would be the coordinates. A short whole number there is the tail of a decimal.
  const pair = parts.length > 2 ? parts.slice(1, 3) : parts
  if (!/[°º]/.test(line) && (pair.some((c) => /^[-+]?\d{1,3}$/.test(c)) || (parts.length > 3 && pair.some((c) => /^[-+]?\d+$/.test(c))))) return null
  return parts
}

export type PastedPoints = { reading: RawReading; count: number; skipped: string[]; /** Nothing says which number is E and which is N. */ needsOrder: boolean }

/** Points typed or pasted by hand: one per line, an optional name and two coordinates in either order. */
export function readPoints(text: string, chosen: CoordinateOrder | null = null): PastedPoints {
  const vertices: RawVertex[] = []
  const skipped: string[] = []
  let order = chosen
  const lines = text.split(/\r?\n/).filter((l) => l.trim())
  lines.forEach((line, index) => {
    const split = cells(line)
    if (!split || vertices.length >= MAX_VERTICES || split.some((c) => c.length > MAX_TEXT)) return void skipped.push(line.trim())
    const parts = split.filter((c) => c !== '')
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
    order ??= orderOf(first, second)
    vertices.push({ label: asPrinted(label!), first: asPrinted(first), second: asPrinted(second), order: null, altitude: null })
  })
  for (const v of vertices) v.order = order
  // North of the equator both numbers can be below 1,000 km, so their size settles nothing.
  const metres = vertices.flatMap((v) => [v.first!, v.second!].map((p) => parseDecimal(p.text, detectMark([p.text]))?.value ?? 0))
  const needsOrder = order === null && vertices.length > 0 && metres.every((m) => m > 180 && m < 1_000_000)
  return {
    needsOrder,
    count: vertices.length,
    skipped,
    reading: { vertices, legs: [], datum: null, meridianOrZone: null, area: null, perimeter: null, calculationNote: null, returnsToStart: true },
  }
}
