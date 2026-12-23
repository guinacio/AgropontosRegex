import type { Analysis } from '../checks/index.ts'
import { CHECK_ORDER, headline } from '../checks/index.ts'
import type { Parcel } from '../model/types.ts'
import { signedArea, type XY } from '../geo/plane.ts'
import type { LonLat } from '../geo/crs.ts'

export type ExportOptions = {
  title: string
  /** Neighbour names can identify people, so they stay out unless asked for. */
  includeNeighbours: boolean
  now: Date
}

export type ExportInput = { parcel: Parcel; analysis: Analysis; options: ExportOptions }

export const DISCLAIMER = 'Conferência, sem valor legal.'
export const APP_NAME = 'AgroPontos 2'

export const openCounts = ({ findings }: Analysis) => {
  const levels = CHECK_ORDER.map((id) => headline(findings, id).level)
  return { errors: levels.filter((l) => l === 'error').length, attentions: levels.filter((l) => l === 'attention').length }
}

/** Null when any vertex has no place on the map. A polygon with a hole in its data is not exported. */
export function ringLonLat({ parcel, analysis }: ExportInput): LonLat[] | null {
  const { lonLat } = analysis.layout
  return parcel.vertices.length >= 3 && lonLat.every((p) => p !== null) ? (lonLat as LonLat[]) : null
}

export const isCounterclockwise = (ring: LonLat[]) => signedArea(ring.map((p): XY => ({ x: p.lon, y: p.lat }))) > 0

export const summary = ({ analysis, options }: ExportInput): string => {
  const { errors, attentions } = openCounts(analysis)
  return `${DISCLAIMER} Divergências em aberto: ${errors} erro(s), ${attentions} atenção(ões). Gerado por ${APP_NAME} em ${options.now.toISOString().slice(0, 10)}.`
}

export const fixed = (n: number, d: number) => n.toFixed(d).replace(/^-(0(?:\.0*)?)$/, '$1')
