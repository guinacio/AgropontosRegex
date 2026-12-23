import proj4 from 'proj4'
import type { Crs } from '../model/types.ts'
import type { XY } from './plane.ts'

/** EPSG:15485, SAD69 to SIRGAS 2000. Used for both SAD69 realisations. */
const SAD69 = '+ellps=aust_SA +towgs84=-67.35,3.88,-38.22,0,0,0,0'
const GRS80 = '+ellps=GRS80 +towgs84=0,0,0,0,0,0,0'
const LONLAT = `+proj=longlat ${GRS80} +no_defs`

export type LonLat = { lon: number; lat: number }

const build = (def: string) => proj4(def, LONLAT)
const cache = new Map<string, ReturnType<typeof build>>()

export const isPlaceable = (crs: Crs): boolean =>
  (crs.datum === 'SIRGAS2000' || crs.datum === 'WGS84' || crs.datum === 'SAD69') &&
  (crs.kind === 'geographic' || (crs.zone !== undefined && crs.hemisphere !== undefined))

function converter(crs: Crs) {
  const figure = crs.datum === 'SAD69' ? SAD69 : GRS80
  const def =
    crs.kind === 'geographic'
      ? `+proj=longlat ${figure} +no_defs`
      : `+proj=utm +zone=${crs.zone}${crs.hemisphere === 'S' ? ' +south' : ''} ${figure} +units=m +no_defs`
  let c = cache.get(def)
  if (!c) cache.set(def, (c = build(def)))
  return c
}

/** Document coordinates to SIRGAS 2000 longitude and latitude. WGS 84 is treated as the same. */
export function toLonLat(crs: Crs, p: XY): LonLat {
  if (!isPlaceable(crs)) throw new Error('coordinate system is not usable')
  const [lon, lat] = converter(crs).forward([p.x, p.y]) as [number, number]
  return { lon, lat }
}

export function fromLonLat(crs: Crs, p: LonLat): XY {
  if (!isPlaceable(crs)) throw new Error('coordinate system is not usable')
  const [x, y] = converter(crs).inverse([p.lon, p.lat]) as [number, number]
  return { x, y }
}

/** The SIRGAS 2000 UTM grid a point falls in. */
export const gridFor = ({ lon, lat }: LonLat): Crs => ({ datum: 'SIRGAS2000', kind: 'utm', zone: Math.floor((lon + 180) / 6) + 1, hemisphere: lat < 0 ? 'S' : 'N' })

/** A generous rectangle around Brazil, islands included. It catches a wrong zone, not a wrong farm. */
export const inBrazil = ({ lon, lat }: LonLat) => lon > -74.1 && lon < -28.5 && lat > -33.9 && lat < 5.4
