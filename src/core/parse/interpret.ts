import type { AreaMethod, BearingKind, Crs, Datum, Hemisphere, Leg, Parcel, Printed, RawReading, Value, Vertex } from '../model/types.ts'
import { modeOf } from '../model/values.ts'
import { parseBearing, parseGeographic } from './angle.ts'
import { parseArea } from './area.ts'
import { detectMark, parseDecimal, type DecimalMark } from './decimal.ts'
import { namesStart, parseCalculation, parseDatum, parseZone } from './reference.ts'

/** What the user can override when the document is silent or wrong. */
export type InterpretOptions = {
  datum?: Datum | undefined
  zone?: number | undefined
  hemisphere?: Hemisphere | undefined
  decimal?: DecimalMark | undefined
  alqueireHa?: number | undefined
  /** Added to every printed bearing, for magnetic declination or an unknown north. */
  rotationDeg?: number | undefined
  bearingKind?: BearingKind | undefined
  areaMethod?: AreaMethod | undefined
}

const present = (p: Printed | null): p is Printed => p !== null && (p.text.trim() !== '' || p.legible === 'unreadable')

export const documentMark = (raw: RawReading, options: InterpretOptions): DecimalMark =>
  options.decimal ??
  detectMark(
    [
      ...raw.vertices.flatMap((v) => [v.first, v.second, v.altitude]),
      ...raw.legs.map((l) => l.distance),
      raw.perimeter,
    ].flatMap((p) => (p && !/[°º'"]/.test(p.text) ? [p.text] : [])),
  )

type Read = { value: number; step: number } | null

export const readers = {
  metres: (mark: DecimalMark) => (t: string): Read => parseDecimal(t, mark),
  longitude: (t: string): Read => {
    const r = parseGeographic(t, 'longitude')
    return r.ok ? r : null
  },
  latitude: (t: string): Read => {
    const r = parseGeographic(t, 'latitude')
    return r.ok ? r : null
  },
  bearing: (rotation = 0) => (t: string): Read => {
    const r = parseBearing(t)
    return r.ok ? { value: (((r.value + rotation) % 360) + 360) % 360, step: r.step } : null
  },
}

function toValue(p: Printed | null, read: (t: string) => Read): Value | null {
  if (!present(p)) return null
  const r = p.legible === 'unreadable' ? null : read(p.text)
  return { value: r?.value ?? null, step: r?.step ?? 0, source: p, edited: false }
}

const looksGeographic = (raw: RawReading) => {
  const v = raw.vertices.find((x) => present(x.first))
  if (!v) return false
  if (v.order) return v.order === 'LATLON' || v.order === 'LONLAT'
  if (/[°º]/.test(v.first!.text)) return true
  const n = parseDecimal(v.first!.text, 'dot')
  return n !== null && Math.abs(n.value) <= 180
}

/** Without a printed order, the size decides: in Brazil |longitude| > |latitude| and E stays below 1,000 km. */
function firstIsA(raw: RawReading, geographic: boolean, mark: DecimalMark): boolean {
  const order = raw.vertices.find((v) => v.order)?.order
  if (order) return order === 'EN' || order === 'LONLAT'
  for (const v of raw.vertices) {
    if (!v.first || !v.second) continue
    if (geographic) {
      const [p, q] = [parseGeographic(v.first.text, 'longitude'), parseGeographic(v.second.text, 'longitude')]
      if (p.ok && q.ok) return Math.abs(p.value) > Math.abs(q.value)
    } else {
      const [p, q] = [parseDecimal(v.first.text, mark), parseDecimal(v.second.text, mark)]
      if (p && q) return p.value < q.value
    }
  }
  return true
}

function crsOf(raw: RawReading, options: InterpretOptions, geographic: boolean, vertices: Vertex[]): Crs {
  const datum = options.datum ?? (raw.datum ? parseDatum(raw.datum.text) : raw.meridianOrZone ? parseDatum(raw.meridianOrZone.text) : 'UNKNOWN')
  if (geographic) return { datum, kind: 'geographic' }
  const printed = raw.meridianOrZone ? parseZone(raw.meridianOrZone.text) : null
  const zone = options.zone ?? printed?.zone
  // South of the equator N counts down from 10,000 km. No northing north of it in Brazil passes 600 km.
  const n = vertices.find((v) => v.b?.value != null)?.b?.value
  const bySize: Hemisphere | undefined = n == null ? undefined : n > 1_000_000 ? 'S' : 'N'
  const hemisphere = options.hemisphere ?? printed?.hemisphere ?? bySize
  return { datum, kind: 'utm', ...(zone !== undefined && { zone }), ...(hemisphere && { hemisphere }) }
}

/** A stream or road with no measurements is still a stretch of the perimeter. */
const blank = (l: RawReading['legs'][number] | undefined) => !l || !(present(l.bearing) || present(l.distance) || present(l.neighbour) || l.follows === 'watercourse' || l.follows === 'road')

export function interpret(raw: RawReading, options: InterpretOptions = {}): Parcel {
  const mark = documentMark(raw, options)
  const geographic = looksGeographic(raw)
  const aFirst = firstIsA(raw, geographic, mark)
  const metres = readers.metres(mark)
  const bearing = readers.bearing(options.rotationDeg)

  let source = raw.vertices
  const legsRaw = [...raw.legs]
  // A list that repeats the first label at the end closes the ring. It is not one more vertex.
  const [first, last] = [source[0], source.at(-1)]
  let closes = raw.returnsToStart
  const name = first?.label?.text.trim()
  const named = source.filter((v) => v.label?.text.trim() === name).length
  const lastName = last?.label?.text.trim()
  const couldRepeat = source.length > 3 && first && last && lastName && blank(legsRaw[source.length - 1])
  // When every corner is called "marco", only the document can say that the last one is the first.
  if (couldRepeat && name === lastName && (raw.returnsToStart || named === 2)) {
    const read = (p: Printed | null, isA: boolean) => (present(p) ? (geographic ? (isA ? readers.longitude : readers.latitude) : metres)(p.text) : null)
    const near = (p: Printed | null, q: Printed | null, isA: boolean) => {
      const [s, t] = [read(p, isA), read(q, isA)]
      return !s || !t || Math.abs(s.value - t.value) <= 1.5 * Math.max(s.step, t.step)
    }
    // The same name in another place is a disagreement to show, not a repetition to drop.
    closes = near(first.first, last.first, aFirst) && near(first.second, last.second, !aFirst)
    if (closes) source = source.slice(0, -1)
  } else if (couldRepeat && raw.returnsToStart && !present(last.first) && !present(last.second) && namesStart(lastName, name ?? '')) {
    // Without names, the text returns to "o marco onde teve início".
    source = source.slice(0, -1)
  }

  // An open traverse ends at one more corner than it has legs. A list of coordinates already names every corner.
  const lastLeg = legsRaw.findLastIndex((l) => !blank(l))
  const listed = source.filter((v) => present(v.first) && present(v.second)).length
  const traverse = listed < 2 || listed * 2 < source.length
  const count = Math.max(source.length, closes ? lastLeg + 1 : traverse && lastLeg >= 0 ? lastLeg + 2 : 0)
  const vertices: Vertex[] = Array.from({ length: count }, (_, i) => {
    const v = source[i]
    const [pa, pb] = v ? (aFirst ? [v.first, v.second] : [v.second, v.first]) : [null, null]
    return {
      id: `v${i + 1}`,
      label: v?.label?.text.trim() || String(i + 1),
      a: toValue(pa, geographic ? readers.longitude : metres),
      b: toValue(pb, geographic ? readers.latitude : metres),
      altitude: toValue(v?.altitude ?? null, metres),
    }
  })
  const legs: Leg[] = vertices.map((v, i) => {
    const l = legsRaw[i]
    return {
      from: v.id,
      to: vertices[(i + 1) % count]!.id,
      bearing: toValue(l?.bearing ?? null, bearing),
      distance: toValue(l?.distance ?? null, metres),
      neighbour: l?.neighbour?.text.trim() || null,
      follows: l?.follows ?? 'unknown',
    }
  })

  const said = parseCalculation(raw.calculationNote?.text ?? '')
  const rotated = (options.rotationDeg ?? 0) !== 0
  return {
    crs: crsOf(raw, options, geographic, vertices),
    mode: modeOf(vertices),
    bearingKind: options.bearingKind ?? (rotated ? 'plane' : said.bearingKind),
    areaMethod: options.areaMethod ?? said.areaMethod,
    vertices,
    legs,
    statedAreaHa: toValue(raw.area, (t) => {
      const r = parseArea(t, mark, options.alqueireHa)
      return r.ok ? r : null
    }),
    statedPerimeterM: toValue(raw.perimeter, metres),
    returnsToStart: closes,
  }
}
