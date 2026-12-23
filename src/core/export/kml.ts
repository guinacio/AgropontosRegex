import { isCounterclockwise, ringLonLat, summary, fixed, type ExportInput } from './common.ts'

// Characters XML 1.0 does not allow are dropped, the five special ones are escaped.
export const escapeXml = (s: string) =>
  s
    // oxlint-disable-next-line no-control-regex
    .replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, '')
    .replace(/[<>&'"]/g, (c) => ({ '<': '&lt;', '>': '&gt;', '&': '&amp;', "'": '&apos;', '"': '&quot;' })[c]!)

export function toKml(input: ExportInput): string | null {
  const ring = ringLonLat(input)
  if (!ring) return null
  const { parcel, options } = input
  const at = (i: number) => `${fixed(ring[i]!.lon, 9)},${fixed(ring[i]!.lat, 9)}`
  const order = ring.map((_, i) => i)
  if (!isCounterclockwise(ring)) order.reverse()
  const points = parcel.vertices.map((v, i) => {
    const neighbour = options.includeNeighbours ? parcel.legs[i]!.neighbour : null
    return `      <Placemark>
        <name>${escapeXml(v.label)}</name>${neighbour ? `\n        <description>${escapeXml(neighbour)}</description>` : ''}
        <styleUrl>#vertice</styleUrl>
        <Point><coordinates>${at(i)}</coordinates></Point>
      </Placemark>`
  })
  return `<?xml version="1.0" encoding="UTF-8"?>
<kml xmlns="http://www.opengis.net/kml/2.2">
  <Document>
    <name>${escapeXml(options.title)}</name>
    <description>${escapeXml(summary(input))}</description>
    <Style id="perimetro">
      <LineStyle><color>ff6b5d0b</color><width>2.5</width></LineStyle>
      <PolyStyle><color>336b5d0b</color></PolyStyle>
    </Style>
    <Style id="vertice"><IconStyle><scale>0.5</scale></IconStyle><LabelStyle><scale>0.8</scale></LabelStyle></Style>
    <Placemark>
      <name>${escapeXml(options.title)}</name>
      <styleUrl>#perimetro</styleUrl>
      <Polygon><tessellate>1</tessellate><outerBoundaryIs><LinearRing><coordinates>${[...order, order[0]!].map(at).join(' ')}</coordinates></LinearRing></outerBoundaryIs></Polygon>
    </Placemark>
    <Folder>
      <name>Vértices</name>
${points.join('\n')}
    </Folder>
  </Document>
</kml>
`
}
