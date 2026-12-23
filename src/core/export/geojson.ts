import { openCounts, isCounterclockwise, ringLonLat, DISCLAIMER, type ExportInput } from './common.ts'

const round = (n: number) => Math.round(n * 1e9) / 1e9

/** RFC 7946: longitude first, outer ring counterclockwise, first position repeated at the end. */
export function toGeoJson(input: ExportInput): string | null {
  const ring = ringLonLat(input)
  if (!ring) return null
  const { parcel, analysis, options } = input
  const positions = ring.map((p) => [round(p.lon), round(p.lat)])
  const outer = isCounterclockwise(ring) ? positions : positions.toReversed()
  const { errors, attentions } = openCounts(analysis)
  const collection = {
    type: 'FeatureCollection',
    features: [
      {
        type: 'Feature',
        geometry: { type: 'Polygon', coordinates: [[...outer, outer[0]]] },
        properties: { nome: options.title, aviso: DISCLAIMER, erros_em_aberto: errors, atencoes_em_aberto: attentions, gerado_em: options.now.toISOString().slice(0, 10) },
      },
      ...parcel.vertices.map((v, i) => ({
        type: 'Feature',
        geometry: { type: 'Point', coordinates: positions[i] },
        properties: { vertice: v.label, ordem: i + 1, ...(options.includeNeighbours && { confrontante: parcel.legs[i]!.neighbour }) },
      })),
    ],
  }
  return JSON.stringify(collection, null, 2) + '\n'
}
