import { formatAzimuth, formatDms } from '../parse/angle.ts'
import { bareNumber } from '../parse/decimal.ts'
import type { Crs, Value } from './types.ts'

export const places = (step: number) => Math.min(6, Math.max(0, Math.round(-Math.log10(step || 1))))

export const formatNumber = (n: number, decimals: number, locale = 'pt-BR') =>
  n.toLocaleString(locale, { minimumFractionDigits: decimals, maximumFractionDigits: decimals })

/** Seconds decimals that match an angular step. */
const secondPlaces = (step: number) => places(step * 3600)

export const formatCoordinate = (n: number, crs: Crs, step: number, locale = 'pt-BR') =>
  crs.kind === 'geographic' ? formatDms(n, secondPlaces(step), locale === 'pt-BR') : formatNumber(n, places(step), locale)

type Field = 'a' | 'b' | 'altitude' | 'bearing' | 'distance'

/** Shows the document's own text until someone edits the number. */
export function formatValue(v: Value, field: Field, crs: Crs, locale = 'pt-BR'): string {
  if (v.value === null) return v.source?.text ?? ''
  const text = v.source?.text
  if (text !== undefined && !v.edited) return field === 'bearing' ? text : bareNumber(text)
  if (field === 'bearing') return formatAzimuth(v.value, v.step)
  if (field === 'a' || field === 'b') return formatCoordinate(v.value, crs, v.step, locale)
  return formatNumber(v.value, places(v.step), locale)
}
