import { toLonLat } from '../../src/core/geo/crs.ts'
import { localPlane, meanPoint, type Geodetic } from '../../src/core/geo/local.ts'
import { azimuth, distance, perimeter, signedArea, type XY } from '../../src/core/geo/plane.ts'
import { formatNumber } from '../../src/core/model/format.ts'
import { formatAzimuth, formatDms } from '../../src/core/parse/angle.ts'
import type { Box, Crs, Follows, Printed, RawLeg, RawReading, RawVertex } from '../../src/core/model/types.ts'
import { Sheet } from './page.ts'

export type Truth = { crs: Crs | null; vertices: { label: string; lon: number; lat: number }[] | null; areaHa: number | null; perimeterM: number | null }
export type Fixture = {
  id: string
  title: string
  pdf: Uint8Array
  reading: RawReading
  truth: Truth
  /** Printed again as a bad scan, with no text layer. */
  scan?: { angleDeg: number; noise: number; contrast: number }
}

const n2 = (n: number) => formatNumber(n, 2)
const next = <T>(xs: T[], i: number) => xs[(i + 1) % xs.length]!

/** Builds a reading whose boxes come from where the generator drew each value. */
class Reader {
  private readonly boxes: Record<string, Box>
  constructor(boxes: Record<string, Box>) {
    this.boxes = boxes
  }
  at = (tag: string, text: string, legible: Printed['legible'] = 'clear'): Printed => {
    const box = this.boxes[tag]
    if (!box) throw new Error(`nothing drawn for ${tag}`)
    return { text, box, legible }
  }
  maybe = (tag: string, text: string | null) => (text === null || !this.boxes[tag] ? null : this.at(tag, text))
}
const empty: RawReading = { vertices: [], legs: [], datum: null, meridianOrZone: null, area: null, perimeter: null, calculationNote: null, returnsToStart: false }

const pages = (s: Sheet, kind: string) => {
  s.paragraph(`**${kind}**`, { align: 'center', size: 12 })
}

/* The plot of the approved mockup: Fazenda Santa Aurélia, 12 corners, SIRGAS 2000, zone 23S. */
const AURELIA: XY[] = (
  [
    [412318.42, 7642905.16], [412742.87, 7643021.55], [413106.31, 7642874.9], [413391.76, 7642941.28],
    [413587.05, 7642603.72], [413498.63, 7642331.07], [413642.18, 7642018.44], [413275.9, 7641786.23],
    [412894.37, 7641862.71], [412611.08, 7641695.48], [412240.55, 7641933.86], [412127.93, 7642417.39],
  ] as const
).map(([x, y]) => ({ x, y }))
const AURELIA_NEIGHBOURS: [number, string, Follows][] = [
  [0, 'Estrada Municipal VIP-040', 'road'],
  [3, 'Fazenda Boa Esperança, mat. 8.117', 'line'],
  [6, 'Córrego do Jatobá', 'watercourse'],
  [10, 'Sítio Três Barras, mat. 9.530', 'line'],
]
const UTM23: Crs = { datum: 'SIRGAS2000', kind: 'utm', zone: 23, hemisphere: 'S' }

async function utmProse(): Promise<{ sheet: Sheet; reading: RawReading; truth: Truth; pdf: Uint8Array }> {
  const ring = AURELIA
  const labels = ring.map((_, i) => `P-${String(i + 1).padStart(2, '0')}`)
  const area = `${formatNumber(Math.abs(signedArea(ring)) / 1e4, 4)} ha`
  const around = `${n2(perimeter(ring))} m`
  const bearing = ring.map((p, i) => formatAzimuth(azimuth(p, next(ring, i))))
  const dist = ring.map((p, i) => n2(distance(p, next(ring, i))))
  const neighbour = (i: number) => AURELIA_NEIGHBOURS.findLast(([from]) => from <= i)!

  const s = await Sheet.open({ title: 'Matrícula 12.408 (fictícia)', margin: 54, size: 12.6, leading: 1.66 })
  s.paragraph('**REGISTRO DE IMÓVEIS DA COMARCA DE VALE DO IPÊ, MG**', { align: 'center' })
  s.paragraph('Livro nº 2, Registro Geral', { align: 'center' })
  s.rule()
  s.gap(9)
  s.paragraph('Matrícula **12.408**. Ficha 01 verso. 14 de março de 2016.', { align: 'left' })
  s.rule()
  s.gap(12)
  s.paragraph(`**IMÓVEL:** Fazenda Santa Aurélia, situada neste município, com área de {area|${area}} e perímetro de {perimeter|${around}}. **PROPRIETÁRIO:** [[88]], CPF [[62]].`)
  let text = `**DESCRIÇÃO DO PERÍMETRO:** Inicia-se a descrição deste perímetro no vértice `
  ring.forEach((p, i) => {
    text += `**{l${i}|${labels[i]}},** de coordenadas N {n${i}|${n2(p.y)}} m e E {e${i}|${n2(p.x)}} m; deste, segue `
    const [from, name] = neighbour(i)
    if (from === i) text += `confrontando com {c${i}|${name}}, `
    text += `com azimute de {az${i}|${bearing[i]}} e distância de {d${i}|${dist[i]}} m até o vértice `
  })
  s.paragraph(`${text} **P-01**, ponto inicial da descrição deste perímetro.`)
  s.paragraph(
    'Todas as coordenadas aqui descritas estão georreferenciadas ao Sistema Geodésico Brasileiro e encontram-se representadas no Sistema UTM, referenciadas ao {zone|Meridiano Central 45° WGr, fuso 23S}, tendo como datum o {datum|SIRGAS 2000}. {note|Todos os azimutes e distâncias, área e perímetro} foram calculados no plano de projeção UTM.',
  )
  const pdf = await s.save()
  const r = new Reader(s.boxes)
  const reading: RawReading = {
    vertices: ring.map((p, i): RawVertex => ({ label: r.at(`l${i}`, labels[i]!), first: r.at(`n${i}`, n2(p.y)), second: r.at(`e${i}`, n2(p.x)), order: 'NE', altitude: null })),
    legs: ring.map((_, i): RawLeg => {
      const [from, name, follows] = neighbour(i)
      return { bearing: r.at(`az${i}`, bearing[i]!), distance: r.at(`d${i}`, dist[i]!), neighbour: r.at(`c${from}`, name), follows }
    }),
    datum: r.at('datum', 'SIRGAS 2000'),
    meridianOrZone: r.at('zone', 'Meridiano Central 45° WGr, fuso 23S'),
    area: r.at('area', area),
    perimeter: r.at('perimeter', around),
    calculationNote: r.at('note', 'Todos os azimutes e distâncias, área e perímetro foram calculados no plano de projeção UTM'),
    returnsToStart: true,
  }
  const truth: Truth = { crs: UTM23, vertices: ring.map((p, i) => ({ label: labels[i]!, ...toLonLat(UTM23, p) })), areaHa: Math.abs(signedArea(ring)) / 1e4, perimeterM: perimeter(ring) }
  return { sheet: s, reading, truth, pdf }
}

/** Corners on a local plane, turned into rounded latitude and longitude, then measured from what is printed. */
function geodeticPlot(origin: Geodetic, corners: [number, number, number][]) {
  const plane = localPlane(origin)
  const round = (v: number) => Math.round(v * 3_600_000) / 3_600_000
  const points: Geodetic[] = corners.map(([x, y, dh]) => {
    const q = plane.fromPlane({ x, y })
    return { lon: round(q.lon), lat: round(q.lat), h: Math.round((origin.h + dh) * 100) / 100 }
  })
  const legs = points.map((p, i) => {
    const e = localPlane(p).toPlane(next(points, i))
    return { azimuth: azimuth({ x: 0, y: 0 }, e), distance: distance({ x: 0, y: 0 }, e) }
  })
  const local = localPlane(meanPoint(points))
  return { points, legs, areaHa: Math.abs(signedArea(points.map((p) => local.toPlane(p)))) / 1e4, perimeterM: legs.reduce((sum, l) => sum + l.distance, 0) }
}
const GEO: Crs = { datum: 'SIRGAS2000', kind: 'geographic' }

async function sigefTable(): Promise<Fixture> {
  const plot = geodeticPlot({ lon: -47.6124, lat: -12.3187, h: 612 }, [
    [0, 0, 1.3], [310, 95, 0.4], [596, 42, -2.1], [842, 188, -3.6], [905, -164, -6.2], [688, -418, -9.8], [402, -371, -8.3], [173, -505, -11.1], [-96, -287, -4.7], [-141, -108, -0.9],
  ])
  const labels = plot.points.map((_, i) => `AGPX-${i % 3 === 1 ? 'P' : 'M'}-${String(41 + i).padStart(4, '0')}`)
  const names = ['Fazenda Riacho Doce, mat. 2.044', 'Fazenda Riacho Doce, mat. 2.044', 'Estrada vicinal ES-12', 'Estrada vicinal ES-12', 'Sítio Pedra Lisa, mat. 1.873', 'Sítio Pedra Lisa, mat. 1.873', 'Ribeirão das Antas', 'Ribeirão das Antas', 'Chácara Bela Vista, mat. 3.310', 'Chácara Bela Vista, mat. 3.310']
  const lon = plot.points.map((p) => formatDms(p.lon, 3))
  const lat = plot.points.map((p) => formatDms(p.lat, 3))
  const alt = plot.points.map((p) => n2(p.h))
  const az = plot.legs.map((l) => formatAzimuth(l.azimuth, 1 / 60))
  const d = plot.legs.map((l) => n2(l.distance))
  const area = `${formatNumber(plot.areaHa, 4)} ha`
  const around = `${n2(plot.perimeterM)} m`

  const s = await Sheet.open({ title: 'Memorial em tabela (fictício)', margin: 44, size: 10 })
  pages(s, 'MEMORIAL DESCRITIVO')
  s.rule()
  s.gap(10)
  s.paragraph('Denominação: Fazenda Lagoa Funda. Matrícula do imóvel: 5.561. Município/UF: Serra Clara, TO.', { align: 'left' })
  s.paragraph('Proprietário: [[110]] CPF: [[70]]', { align: 'left' })
  s.paragraph('Sistema Geodésico de referência: {datum|SIRGAS 2000}. Coordenadas: latitude, longitude e altitude geodésicas.', { align: 'left' })
  s.paragraph(`{note|Área (Sistema Geodésico Local)}: {area|${area}}. Perímetro: {perimeter|${around}}. Azimutes: azimutes geodésicos.`, { align: 'left' })
  s.gap(6)
  s.paragraph('**DESCRIÇÃO DA PARCELA**', { align: 'center' })
  s.table(
    [0.135, 0.145, 0.145, 0.095, 0.135, 0.08, 0.08, 0.185],
    [
      ['Vértice', 'Longitude', 'Latitude', 'Altitude (m)', 'Vante', 'Azimute', 'Dist. (m)', 'Confrontações'],
      ...labels.map((l, i) => [`{l${i}|${l}}`, `{lon${i}|${lon[i]}}`, `{lat${i}|${lat[i]}}`, `{h${i}|${alt[i]}}`, next(labels, i), `{az${i}|${az[i]}}`, `{d${i}|${d[i]}}`, `{c${i}|${names[i]!.replace(', ', ' ')}}`]),
    ],
    { size: 7.3 },
  )
  const r = new Reader(s.boxes)
  return {
    id: 'sigef-table',
    title: 'Fazenda Lagoa Funda, matrícula 5.561',
    pdf: await s.save(),
    reading: {
      vertices: labels.map((l, i) => ({ label: r.at(`l${i}`, l), first: r.at(`lon${i}`, lon[i]!), second: r.at(`lat${i}`, lat[i]!), order: 'LONLAT', altitude: r.at(`h${i}`, alt[i]!) })),
      legs: labels.map((_, i) => ({ bearing: r.at(`az${i}`, az[i]!), distance: r.at(`d${i}`, d[i]!), neighbour: r.at(`c${i}`, names[i]!), follows: i === 6 || i === 7 ? 'watercourse' : i === 2 || i === 3 ? 'road' : 'line' })),
      datum: r.at('datum', 'SIRGAS 2000'),
      meridianOrZone: null,
      area: r.at('area', area),
      perimeter: r.at('perimeter', around),
      calculationNote: r.at('note', 'Área (Sistema Geodésico Local). Azimutes: azimutes geodésicos'),
      returnsToStart: true,
    },
    truth: { crs: GEO, vertices: plot.points.map((p, i) => ({ label: labels[i]!, lon: p.lon, lat: p.lat })), areaHa: plot.areaHa, perimeterM: plot.perimeterM },
  }
}

async function twoPages(): Promise<Fixture> {
  const plot = geodeticPlot({ lon: -51.3478, lat: -24.8231, h: 874 }, [
    [0, 0, 0], [184, 121, 3.2], [402, 98, 5.9], [655, 214, 8.1], [811, 63, 6.6], [774, -195, 2.4], [903, -402, -3.8], [641, -533, -8.5], [377, -468, -9.9], [220, -590, -14.2], [-38, -431, -11.7], [-122, -176, -4.4],
  ])
  const labels = plot.points.map((_, i) => `FNX-M-${String(301 + i)}`)
  const names: Record<number, [string, Follows]> = { 0: ['Rodovia Municipal RM-07', 'road'], 4: ['Fazenda Três Lagoas, mat. 4.902', 'line'], 8: ['Rio do Peixe Pequeno', 'watercourse'] }
  const holder = (i: number) => Math.max(...Object.keys(names).map(Number).filter((k) => k <= i))
  const lon = plot.points.map((p) => formatDms(p.lon, 3))
  const lat = plot.points.map((p) => formatDms(p.lat, 3))
  const alt = plot.points.map((p) => n2(p.h))
  const az = plot.legs.map((l) => formatAzimuth(l.azimuth, 1 / 60))
  const d = plot.legs.map((l) => n2(l.distance))
  const area = `${formatNumber(plot.areaHa, 4)} ha`
  const around = `${n2(plot.perimeterM)} m`
  const SPLIT = 7

  const s = await Sheet.open({ title: 'Memorial em duas páginas (fictício)', size: 12, leading: 1.9 })
  pages(s, 'MEMORIAL DESCRITIVO')
  s.paragraph(`Imóvel: Sítio Água Clara. Matrícula 21.730. Município: Pinhal Alto, PR. Proprietário: [[96]]. Área ({note|Sistema Geodésico Local}): {area|${area}}. Perímetro: {perimeter|${around}}. Sistema de referência: {datum|SIRGAS 2000}, com azimutes geodésicos.`)
  let text = 'Inicia-se a descrição deste perímetro no vértice '
  const piece = (i: number) => {
    let t = `**{l${i}|${labels[i]}},** de coordenadas (longitude {lon${i}|${lon[i]}},`
    if (i === SPLIT) {
      s.paragraph(text + t)
      s.newPage()
      text = ''
      t = ''
    }
    t += ` latitude {lat${i}|${lat[i]}} e altitude {h${i}|${alt[i]}} m); deste, segue `
    if (names[i]) t += `confrontando com {c${i}|${names[i][0]}}, `
    return t + `com os seguintes azimutes e distâncias: {az${i}|${az[i]}} e {d${i}|${d[i]}} m até o vértice `
  }
  // `piece` restarts `text` at the page break, so it must run before `text` is read.
  for (let i = 0; i < labels.length; i++) {
    const part = piece(i)
    text += part
  }
  s.paragraph(`${text} **${labels[0]}**, ponto inicial da descrição deste perímetro.`)
  const r = new Reader(s.boxes)
  return {
    id: 'two-pages',
    title: 'Sítio Água Clara, matrícula 21.730',
    pdf: await s.save(),
    reading: {
      vertices: labels.map((l, i) => ({ label: r.at(`l${i}`, l), first: r.at(`lon${i}`, lon[i]!), second: r.at(`lat${i}`, lat[i]!), order: 'LONLAT', altitude: r.at(`h${i}`, alt[i]!) })),
      legs: labels.map((_, i) => ({ bearing: r.at(`az${i}`, az[i]!), distance: r.at(`d${i}`, d[i]!), neighbour: r.at(`c${holder(i)}`, names[holder(i)]![0]), follows: names[holder(i)]![1] })),
      datum: r.at('datum', 'SIRGAS 2000'),
      meridianOrZone: null,
      area: r.at('area', area),
      perimeter: r.at('perimeter', around),
      calculationNote: r.at('note', 'Sistema Geodésico Local, com azimutes geodésicos'),
      returnsToStart: true,
    },
    truth: { crs: GEO, vertices: plot.points.map((p, i) => ({ label: labels[i]!, lon: p.lon, lat: p.lat })), areaHa: plot.areaHa, perimeterM: plot.perimeterM },
  }
}

async function sad69Traverse(): Promise<Fixture> {
  const crs: Crs = { datum: 'SAD69', kind: 'utm', zone: 22, hemisphere: 'S' }
  const ring: XY[] = ([[0, 0], [287.4, 66.2], [541.9, -38.7], [618.3, -301.5], [402.6, -512.8], [131.2, -468.1], [-94.7, -266.9]] as const).map(([x, y]) => ({ x: 641820.35 + x, y: 9214577.81 + y }))
  const labels = ring.map((_, i) => `M-${201 + i}`)
  const az = ring.map((p, i) => formatAzimuth(azimuth(p, next(ring, i))))
  const d = ring.map((p, i) => n2(distance(p, next(ring, i))))
  const area = `${formatNumber(Math.abs(signedArea(ring)) / 1e4, 4)} ha`
  const around = `${n2(perimeter(ring))} m`
  const s = await Sheet.open({ title: 'Caminhamento em SAD69 (fictício)' })
  pages(s, 'MEMORIAL DESCRITIVO')
  s.paragraph(`Gleba Castanheira, município de Rio Manso do Norte, PA. Área de {area|${area}} e perímetro de {perimeter|${around}}.`)
  let text = `Partindo do marco **{l0|M-201},** definido pela coordenada plana UTM E {e0|${n2(ring[0]!.x)}} m e N {n0|${n2(ring[0]!.y)}} m, {datum|SAD 69}, {zone|fuso 22S, Meridiano Central 51° WGr}, `
  ring.forEach((_, i) => {
    text += `${i ? 'daí, ' : ''}seguindo com uma distância de {d${i}|${d[i]}} metros e com o azimute plano de {az${i}|${az[i]}}, chega-se ao marco ${i + 1 < ring.length ? `**{l${i + 1}|${labels[i + 1]}};** ` : '**M-201**, '}`
  })
  s.paragraph(`${text} onde teve início esta descrição.`)
  s.paragraph('{note|Azimutes, distâncias e área calculados no plano de projeção UTM.}')
  const r = new Reader(s.boxes)
  return {
    id: 'sad69-traverse',
    title: 'Gleba Castanheira',
    pdf: await s.save(),
    reading: {
      vertices: labels.map((l, i) => ({ label: r.at(`l${i}`, l), first: i ? null : r.at('e0', n2(ring[0]!.x)), second: i ? null : r.at('n0', n2(ring[0]!.y)), order: i ? null : 'EN', altitude: null })),
      legs: labels.map((_, i) => ({ bearing: r.at(`az${i}`, az[i]!), distance: r.at(`d${i}`, d[i]!), neighbour: null, follows: 'line' })),
      datum: r.at('datum', 'SAD 69'),
      meridianOrZone: r.at('zone', 'fuso 22S, Meridiano Central 51° WGr'),
      area: r.at('area', area),
      perimeter: r.at('perimeter', around),
      calculationNote: r.at('note', 'Azimutes, distâncias e área calculados no plano de projeção UTM.'),
      returnsToStart: true,
    },
    truth: { crs, vertices: ring.map((p, i) => ({ label: labels[i]!, ...toLonLat(crs, p) })), areaHa: Math.abs(signedArea(ring)) / 1e4, perimeterM: perimeter(ring) },
  }
}

async function rumos1978(): Promise<Fixture> {
  // Quadrant bearings to the degree. The last leg follows a stream and has a length but no direction.
  const legs: [string, number, string, string, Follows][] = [
    ['77° SO', 257, '511,50', 'terras da Fazenda Bom Retiro', 'line'],
    ['85° NO', 275, '304,00', 'terras da Fazenda Bom Retiro', 'line'],
    ['12° NO', 348, '426,00', 'terras do Sítio Palmital', 'line'],
    ['48° NE', 48, '388,00', 'a estrada de Vila Nova', 'road'],
    ['81° SE', 99, '472,50', 'a estrada de Vila Nova', 'road'],
  ]
  const s = await Sheet.open({ title: 'Transcrição de 1978 (fictícia)', typewriter: true, size: 11.4, leading: 1.75 })
  s.paragraph('**REGISTRO DE IMÓVEIS DE VILA NOVA, SP**', { align: 'center' })
  s.paragraph('Matrícula nº 318. Em 9 de maio de 1978.', { align: 'center' })
  s.gap(6)
  let text = '**IMÓVEL:** Uma gleba de terras com a área de {area|19,53 alqueires}, denominada Sítio Cachoeirinha, dentro das seguintes divisas e confrontações: Começa em um marco de madeira cravado na barra do córrego da Onça; daí segue com o rumo de '
  legs.forEach(([rumo, , d, name], i) => {
    text += `${i ? 'daí segue com o rumo de ' : ''}{az${i}|${rumo}} por {d${i}|${d}} metros, confrontando com {c${i}|${name}}, até outro marco; `
  })
  text += 'daí desce pelo {c5|córrego da Onça}, com a extensão de {d5|701,00} metros, até o marco onde teve início.'
  s.paragraph(text)
  s.paragraph('**PROPRIETÁRIO:** [[130]], lavrador, residente neste município.')
  const r = new Reader(s.boxes)
  const none: RawVertex = { label: null, first: null, second: null, order: null, altitude: null }
  return {
    id: 'rumos-1978',
    title: 'Sítio Cachoeirinha, matrícula 318',
    pdf: await s.save(),
    scan: { angleDeg: -0.7, noise: 26, contrast: 0.78 },
    reading: {
      ...empty,
      vertices: Array.from({ length: 6 }, () => none),
      legs: [
        ...legs.map(([rumo, , d, name, follows], i): RawLeg => ({ bearing: r.at(`az${i}`, rumo), distance: r.at(`d${i}`, d), neighbour: r.at(`c${i}`, name), follows })),
        { bearing: null, distance: r.at('d5', '701,00'), neighbour: r.at('c5', 'córrego da Onça'), follows: 'watercourse' },
      ],
      area: r.at('area', '19,53 alqueires'),
      returnsToStart: true,
    },
    truth: { crs: null, vertices: null, areaHa: null, perimeterM: null },
  }
}

async function notAMatricula(): Promise<Fixture> {
  const s = await Sheet.open({ title: 'Ata de reunião (fictícia)' })
  pages(s, 'ATA DE REUNIÃO')
  s.paragraph('Aos doze dias do mês de agosto, reuniram-se os associados da Cooperativa Vale Verde para tratar da compra de um trator e da reforma do galpão. A proposta de R$ 184.500,00 foi aprovada por 23 votos a 4. A próxima reunião ficou marcada para o dia 9 de setembro, às 19h30, na sede.')
  s.paragraph('Nada mais havendo a tratar, foi encerrada a sessão, da qual se lavrou esta ata.')
  return { id: 'not-a-matricula', title: 'Ata de reunião', pdf: await s.save(), reading: empty, truth: { crs: null, vertices: null, areaHa: null, perimeterM: null } }
}

export async function allFixtures(): Promise<Fixture[]> {
  const clean = await utmProse()
  const misread = structuredClone(clean.reading)
  // The document prints 331. This reading says 381, the mistake the app has to catch.
  misread.vertices[5]!.first!.text = '7.642.381,07'
  misread.vertices[8]!.second!.legible = 'doubtful'
  return [
    { id: 'utm-misread', title: 'Fazenda Santa Aurélia, matrícula 12.408', pdf: clean.pdf, reading: misread, truth: clean.truth, scan: { angleDeg: 0.6, noise: 20, contrast: 0.84 } },
    { id: 'utm-prose', title: 'Fazenda Santa Aurélia, matrícula 12.408', pdf: clean.pdf, reading: clean.reading, truth: clean.truth },
    await sigefTable(),
    await twoPages(),
    await sad69Traverse(),
    await rumos1978(),
    await notAMatricula(),
  ]
}

