import type { DecimalMark, Parsed } from './decimal.ts'

export type AngleProblem = 'minutes' | 'seconds' | 'azimuth' | 'rumo' | 'latitude' | 'longitude' | 'unreadable'
export type AngleResult = ({ ok: true } & Parsed) | { ok: false; problem: AngleProblem }

const fail = (problem: AngleProblem): AngleResult => ({ ok: false, problem })

const tidy = (s: string) =>
  s
    .replace(/[\u00a0\u202f]/g, ' ')
    .replace(/[º˚]/g, '°')
    .replace(/[′’‘´`]/g, "'")
    .replace(/[″”“]/g, '"')
    .replace(/'\s*'/g, '"')
    .trim()

/** Unsigned degrees, minutes and seconds. The degree sign is required: a bare "190013" is not an angle. */
function magnitude(s: string): AngleResult {
  const m = /^(\d{1,3})\s*°\s*(?:(\d{1,2})(?:[.,](\d+))?\s*'\s*(?:(\d{1,2})(?:[.,](\d+))?\s*"?)?)?$/.exec(s)
  if (m) {
    const [, d, min, minFrac, sec, secFrac] = m
    if (min !== undefined && Number(min) >= 60) return fail('minutes')
    if (sec !== undefined && Number(sec) >= 60) return fail('seconds')
    if (minFrac && sec !== undefined) return fail('unreadable')
    const minutes = Number(`${min ?? 0}.${minFrac ?? 0}`)
    const seconds = Number(`${sec ?? 0}.${secFrac ?? 0}`)
    const step =
      sec !== undefined ? 10 ** -(secFrac?.length ?? 0) / 3600 : min !== undefined ? 10 ** -(minFrac?.length ?? 0) / 60 : 1
    return { ok: true, value: Number(d) + minutes / 60 + seconds / 3600, step }
  }
  const dec = /^(\d{1,3})[.,](\d+)\s*°?$/.exec(s)
  if (dec) return { ok: true, value: Number(`${dec[1]}.${dec[2]}`), step: 10 ** -dec[2]!.length }
  return fail('unreadable')
}

/** Latitude or longitude: "-44°50'26,502\"", "17°15'06\" S", "-44.84069". O is Oeste, L is Leste. */
export function parseGeographic(text: string, axis: 'latitude' | 'longitude', _mark?: DecimalMark): AngleResult {
  let s = tidy(text).replace(/^(?:long(?:itude)?|lat(?:itude)?)\s*[.:=]?\s*/i, '')
  let sign = 1
  const letter = /^([NSEWOL])\s*(?=[\d-])|\s*([NSEWOL])\.?$/i.exec(s)
  if (letter) {
    const l = (letter[1] ?? letter[2])!.toUpperCase()
    if ((axis === 'latitude') !== (l === 'N' || l === 'S')) return fail('unreadable')
    if (l === 'S' || l === 'W' || l === 'O') sign = -1
    s = s.replace(letter[0], '').trim()
  }
  if (/^[-−–+]/.test(s)) {
    if (!s.startsWith('+')) sign = -1
    s = s.slice(1).trim()
  }
  const r = magnitude(s)
  if (!r.ok) return r
  if (r.value > (axis === 'latitude' ? 90 : 180)) return fail(axis)
  return { ...r, value: sign * r.value }
}

const LETTER: Record<string, 'N' | 'S' | 'E' | 'W'> = { N: 'N', S: 'S', E: 'E', L: 'E', W: 'W', O: 'W' }

/** An azimuth, or a "rumo" turned into one. In Portuguese SO is southwest and NO is northwest. */
export function parseBearing(text: string): AngleResult {
  let s = tidy(text).replace(/^(?:az(?:imute)?|rumo)\s*[.:=]?\s*(?:de\s+)?/i, '')
  let ns: string | undefined
  let ew: string | undefined
  const around = /^([NS])\s*(\d.*?)\s*([EWOL])\.?$/i.exec(s)
  const after = /^(\d.*?)\s*([NS])\s*\.?\s*([EWOL])\.?$/i.exec(s)
  const before = /^([NS])\s*\.?\s*([EWOL])\.?\s*(\d.*)$/i.exec(s)
  if (around) [, ns, s, ew] = around as unknown as [string, string, string, string]
  else if (after) [, s, ns, ew] = after as unknown as [string, string, string, string]
  else if (before) [, ns, ew, s] = before as unknown as [string, string, string, string]
  const r = magnitude(s.trim())
  if (!r.ok) return r
  if (ns && ew) {
    if (r.value > 90) return fail('rumo')
    const quadrant = LETTER[ns.toUpperCase()]! + LETTER[ew.toUpperCase()]!
    const value = { NE: r.value, SE: 180 - r.value, SW: 180 + r.value, NW: 360 - r.value }[quadrant]!
    return { ok: true, value: value % 360, step: r.step }
  }
  if (r.value > 360) return fail('azimuth')
  return { ...r, value: r.value % 360 }
}

export function formatDms(deg: number, secondDecimals = 0, comma = true): string {
  const scale = 10 ** secondDecimals
  let units = Math.round(Math.abs(deg) * 3600 * scale)
  const d = Math.floor(units / (3600 * scale))
  units -= d * 3600 * scale
  const m = Math.floor(units / (60 * scale))
  const s = ((units - m * 60 * scale) / scale).toFixed(secondDecimals).padStart(secondDecimals ? 3 + secondDecimals : 2, '0')
  const text = `${d}°${String(m).padStart(2, '0')}'${s}"`
  return (deg < 0 ? '-' : '') + (comma ? text.replace('.', ',') : text)
}

/** Azimuth to the precision the document uses: degrees, minutes or seconds. */
export function formatAzimuth(deg: number, step = 1 / 3600): string {
  const d = ((deg % 360) + 360) % 360
  if (step >= 1) return `${Math.round(d) % 360}°`
  if (step >= 1 / 60 - 1e-9) {
    const min = Math.round(d * 60) % 21600
    return `${Math.floor(min / 60)}°${String(min % 60).padStart(2, '0')}'`
  }
  const text = formatDms(d, Math.max(0, Math.round(-Math.log10(step * 3600))))
  return text.startsWith('360') ? text.replace('360', '0') : text
}
