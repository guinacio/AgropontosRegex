import type { AreaMethod, BearingKind, Datum, Hemisphere } from '../model/types.ts'

const plain = (s: string) =>
  s
    .normalize('NFD')
    .replace(/[\u0300-\u036f]/g, '')
    .toLowerCase()

export function parseDatum(text: string): Datum {
  const s = plain(text).replace(/[\s\-_./]/g, '')
  if (/sirgas/.test(s)) return 'SIRGAS2000'
  if (/wgs(19)?84/.test(s)) return 'WGS84'
  if (/sad(19)?69|southamerican(datum)?(of)?(19)?69/.test(s)) return 'SAD69'
  if (/corrego|alegre|chua|aratu|astro|indianofcarde|sad|wgs|datum/.test(s)) return 'UNSUPPORTED'
  return 'UNKNOWN'
}

/** Central meridians of the UTM zones that cover Brazil, 18 to 25. */
export const zoneOfMeridian = (meridian: number): number | null => {
  const zone = (183 - Math.abs(meridian)) / 6
  return Number.isInteger(zone) && zone >= 18 && zone <= 25 ? zone : null
}
export const meridianOfZone = (zone: number): number => zone * 6 - 183

export type ZoneInfo = { zone?: number; hemisphere?: Hemisphere; meridian?: number; conflict: boolean }

/** Reads "Meridiano Central 45° WGr, fuso 23S", "MC -39", "Zona 22 N". */
export function parseZone(text: string): ZoneInfo {
  const s = plain(text)
  const mc = /(?:meridiano(?:\s+central)?|\bm\.?\s?c\b\.?)\D{0,12}?(-?\s?\d{2})\b/.exec(s) ?? /(\d{2})\s*[°º]?\s*(?:w\.?\s*gr|wgr|w\b|oeste)/.exec(s)
  // "UTM" often stands before a datum, so its number only counts when it can be a zone in Brazil.
  const zn = [/(?:fuso|zona|zone)\D{0,6}?(\d{2})(?!\d)\s*[-,]?\s*([a-z]{0,8})/, /utm\D{0,6}?(\d{2})(?!\d)\s*[-,]?\s*([a-z]{0,8})/, /^\s*(\d{2})\s*[-,]?\s*([a-z])\s*$/]
    .map((r) => r.exec(s))
    .find((m) => m && Number(m[1]) >= 18 && Number(m[1]) <= 25)
  const meridian = mc ? -Math.abs(Number(mc[1]!.replace(/\s/g, ''))) : undefined
  const fromMeridian = meridian === undefined ? undefined : (zoneOfMeridian(meridian) ?? undefined)
  const printed = zn ? Number(zn[1]) : undefined
  let hemisphere: Hemisphere | undefined
  const tail = zn?.[2] ?? ''
  if (/^(n|norte)$/.test(tail) || /hemisferio\s+norte/.test(s)) hemisphere = 'N'
  else if (/^(s|sul|[g-m])$/.test(tail) || /hemisferio\s+sul/.test(s)) hemisphere = 'S'
  const zone = printed ?? fromMeridian
  return {
    ...(zone !== undefined && { zone }),
    ...(hemisphere && { hemisphere }),
    ...(meridian !== undefined && { meridian }),
    conflict: meridian !== undefined && (fromMeridian === undefined || (printed !== undefined && printed !== fromMeridian)),
  }
}

/** What the document says about how azimuths and area were computed. */
export function parseCalculation(text: string): { bearingKind: BearingKind; areaMethod: AreaMethod } {
  const s = plain(text)
  const local = /geodesico\s+local|\bsgl\b|plano\s+topografico/.test(s)
  const utm = /projecao\s+utm|plano\s+utm|plano\s+de\s+projecao/.test(s)
  const bearingKind: BearingKind = /magnetic/.test(s)
    ? 'magnetic'
    : /azimutes?\s+geodesic/.test(s)
      ? 'geodetic'
      : utm || /azimutes?\s+plano/.test(s)
        ? 'plane'
        : 'unknown'
  return { bearingKind, areaMethod: local ? 'local' : utm ? 'utm' : 'unknown' }
}
