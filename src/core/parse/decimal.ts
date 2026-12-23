export type DecimalMark = 'comma' | 'dot'
export type Parsed = { value: number; step: number }

/** Removes spaces used as thousands separators, including the narrow ones. */
const squeeze = (s: string) => s.replace(/[\s\u00a0\u202f]+/g, '')

/** Drops a leading axis letter ("N 7.642...", "E= ...") and a trailing unit ("m", "metros"). */
export function bareNumber(text: string): string {
  return squeeze(text)
    .replace(/^(?:[NEXYneyx]|Long(?:itude)?|Lat(?:itude)?|Alt(?:itude)?)[.:=]?(?=[-+\d])/i, '')
    .replace(/(?:metros?|mts?|m)\.?$/i, '')
    .replace(/[;,.]$/, '')
}

/** The mark this one number proves, or null when it could be read both ways. */
export function markOf(text: string): DecimalMark | null {
  const s = bareNumber(text)
  if (!/^[-+]?\d[\d.,]*$/.test(s)) return null
  const dot = s.lastIndexOf('.')
  const comma = s.lastIndexOf(',')
  if (dot < 0 && comma < 0) return null
  if (dot >= 0 && comma >= 0) return dot > comma ? 'dot' : 'comma'
  const mark = dot >= 0 ? '.' : ','
  const parts = s.replace(/^[-+]/, '').split(mark)
  const other: DecimalMark = mark === '.' ? 'comma' : 'dot'
  const self: DecimalMark = mark === '.' ? 'dot' : 'comma'
  if (parts.length > 2) return other
  const [head = '', tail = ''] = parts
  if (tail.length === 3 && head.length <= 3 && head !== '0') return null
  return self
}

/** One mark for the whole document. Brazilian comma wins when nothing settles it. */
export function detectMark(texts: string[]): DecimalMark {
  let dots = 0
  let commas = 0
  for (const t of texts) {
    const m = markOf(t)
    if (m === 'dot') dots++
    if (m === 'comma') commas++
  }
  return dots > commas ? 'dot' : 'comma'
}

/** Returns null when the text is not a clean number. It never guesses a missing digit. */
export function parseDecimal(text: string, documentMark: DecimalMark = 'comma'): Parsed | null {
  const s = bareNumber(text)
  if (!/^[-+]?\d[\d.,]*$/.test(s)) return null
  const mark = markOf(text) ?? documentMark
  const dec = mark === 'comma' ? ',' : '.'
  const thousands = mark === 'comma' ? '.' : ','
  const sign = s.startsWith('-') ? -1 : 1
  const [whole = '', fraction, extra] = s.replace(/^[-+]/, '').split(dec)
  if (extra !== undefined || fraction?.includes(thousands)) return null
  const groups = whole.split(thousands)
  if (groups.length > 1 && (!/^\d{1,3}$/.test(groups[0]!) || groups.slice(1).some((g) => g.length !== 3))) return null
  const digits = groups.join('')
  const value = sign * Number(fraction ? `${digits}.${fraction}` : digits)
  return Number.isFinite(value) ? { value, step: 10 ** -(fraction?.length ?? 0) } : null
}
