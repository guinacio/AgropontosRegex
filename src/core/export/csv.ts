import { places } from '../model/format.ts'
import { coarsest, num } from '../model/values.ts'
import { fixed, openCounts, type ExportInput } from './common.ts'

export type CsvPreset = 'full' | 'ne' | 'nome-long-lat' | 'local'

/** A cell that starts like a formula gets an apostrophe, so a spreadsheet shows it as text. */
const cell = (value: string | number | null): string => {
  if (value === null) return ''
  if (typeof value === 'number') return String(value)
  const safe = /^[=+\-@\t\r]/.test(value) ? `'${value}` : value
  return /[",\r\n]/.test(safe) ? `"${safe.replaceAll('"', '""')}"` : safe
}

/**
 * Point decimals and comma separators, which is what QGIS reads by default.
 * `ne` and `nome-long-lat` keep the column layouts of the 2023 app.
 */
export function toCsv(input: ExportInput, preset: CsvPreset): string | null {
  const { parcel, analysis, options } = input
  const { points, lonLat } = analysis.layout
  const { crs, vertices, legs } = parcel
  const lines = (header: string[], rows: string[][]) => [header, ...rows].map((r) => r.join(',')).join('\r\n') + '\r\n'

  if (preset === 'local') {
    if (points.some((p) => p === null)) return null
    return lines(['VERTICE', 'X_M', 'Y_M'], vertices.map((v, i) => [cell(v.label), fixed(points[i]!.x, 3), fixed(points[i]!.y, 3)]))
  }
  if (preset === 'nome-long-lat') {
    if (lonLat.some((p) => p === null)) return null
    return lines(['NOME', 'LONG', 'LAT'], vertices.map((v, i) => [cell(v.label), fixed(lonLat[i]!.lon, 9), fixed(lonLat[i]!.lat, 9)]))
  }
  if (crs.kind === 'geographic' && preset === 'ne') return null
  if (parcel.mode === 'unanchored') return null

  const decimals = Math.max(2, places(coarsest(vertices.flatMap((v) => [v.a, v.b]))))
  const own = (i: number): [string, string] => {
    const v = vertices[i]!
    const p = points[i]
    const [a, b] = [num(v.a) ?? (crs.kind === 'utm' ? p?.x : lonLat[i]?.lon), num(v.b) ?? (crs.kind === 'utm' ? p?.y : lonLat[i]?.lat)]
    const d = crs.kind === 'utm' ? decimals : 9
    return [a == null ? '' : fixed(a, d), b == null ? '' : fixed(b, d)]
  }
  if (preset === 'ne') return lines(['N', 'E'], vertices.map((_, i) => own(i).toReversed()))

  const { errors } = openCounts(analysis)
  const header = ['VERTICE', ...(crs.kind === 'utm' ? ['E', 'N'] : ['LONG_DOC', 'LAT_DOC']), 'LONG_SIRGAS2000', 'LAT_SIRGAS2000', 'ALTITUDE_M', 'AZIMUTE_DOC', 'DISTANCIA_DOC_M', ...(options.includeNeighbours ? ['CONFRONTANTE'] : []), 'ERROS_EM_ABERTO']
  return lines(
    header,
    vertices.map((v, i) => {
      const [az, d, h] = [num(legs[i]!.bearing), num(legs[i]!.distance), num(v.altitude)]
      const ll = lonLat[i]
      return [
        cell(v.label),
        ...own(i),
        ll ? fixed(ll.lon, 9) : '',
        ll ? fixed(ll.lat, 9) : '',
        h === null ? '' : String(h),
        az === null ? '' : fixed(az, 6),
        d === null ? '' : String(d),
        ...(options.includeNeighbours ? [cell(legs[i]!.neighbour)] : []),
        String(errors),
      ]
    }),
  )
}
