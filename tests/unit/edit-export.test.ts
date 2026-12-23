import { describe, expect, it, test } from 'vitest'
import { analyse, headline } from '../../src/core/checks/index.ts'
import { replay, type Edit } from '../../src/core/edit/edits.ts'
import { toCsv } from '../../src/core/export/csv.ts'
import { toGeoJson } from '../../src/core/export/geojson.ts'
import { toKml } from '../../src/core/export/kml.ts'
import { openProject, saveProject } from '../../src/core/export/project.ts'
import { formatValue } from '../../src/core/model/format.ts'
import { fromLonLat } from '../../src/core/geo/crs.ts'
import type { ExportInput } from '../../src/core/export/common.ts'
import type { RawReading } from '../../src/core/model/types.ts'
import { documentOf, leg, P, PLOT, vertex } from './build.ts'

const misread = () => {
  const raw = documentOf(PLOT, { area: P('148,7534 ha') })
  raw.vertices[5]!.first = P('7.642.381,07')
  return raw
}
const input = (raw: RawReading, edits: Edit[] = [], over = {}): ExportInput => {
  const { parcel } = replay(raw, edits)
  return { parcel, analysis: analyse(parcel), options: { title: 'Teste', includeNeighbours: false, now: new Date('2026-01-02T12:00:00Z'), ...over } }
}

describe('edits', () => {
  const fix: Edit = { type: 'field', vertexId: 'v6', field: 'b', text: '7.642.331,07' }
  it('a fix clears the error, and undo is a shorter list', () => {
    const seg = (edits: Edit[]) => headline(analyse(replay(misread(), edits).parcel).findings, 'segments').level
    expect(seg([])).toBe('error')
    expect(seg([fix])).toBe('ok')
    expect(replay(misread(), [])).toEqual(replay(misread(), [fix].slice(0, 0)))
  })
  it('keeps the printed text beside the corrected number', () => {
    const { parcel } = replay(misread(), [fix])
    const b = parcel.vertices[5]!.b!
    expect(b).toMatchObject({ value: 7642331.07, edited: true, source: { text: '7.642.381,07' } })
    expect(formatValue(b, 'b', parcel.crs)).toBe('7.642.331,07')
  })
  it('ignores text that is not a number', () => expect(replay(misread(), [{ ...fix, text: 'abc' } as Edit])).toEqual(replay(misread(), [])))
  it('drops the measurements of legs that no longer join the same corners', () => {
    const del = replay(misread(), [{ type: 'delete', vertexId: 'v6' }]).parcel
    expect(del.vertices).toHaveLength(11)
    expect(del.legs[4]).toMatchObject({ from: 'v5', to: 'v7', bearing: null, distance: null })
    expect(del.legs[5]!.bearing).not.toBeNull()
    const add = replay(misread(), [{ type: 'add', id: 'n1', afterId: 'v2' }]).parcel
    expect(add.vertices.map((v) => v.id).slice(0, 4)).toEqual(['v1', 'v2', 'n1', 'v3'])
    expect(add.legs[1]!.bearing).toBeNull()
    const moved = replay(misread(), [{ type: 'move', vertexId: 'v3', by: 1 }, { type: 'move', vertexId: 'v3', by: -1 }]).parcel
    expect(moved.vertices.map((v) => v.id)).toEqual(replay(misread(), []).parcel.vertices.map((v) => v.id))
  })
  it('a start coordinate places an unanchored plot', () => {
    const raw = documentOf(PLOT, { datum: null, meridianOrZone: null })
    raw.vertices = raw.vertices.map((v) => vertex(v.label!.text))
    expect(replay(raw, []).parcel.mode).toBe('unanchored')
    const { parcel } = replay(raw, [
      { type: 'options', patch: { datum: 'SIRGAS2000', zone: 23, hemisphere: 'S' } },
      { type: 'field', vertexId: 'v1', field: 'a', text: '412.318,42' },
      { type: 'field', vertexId: 'v1', field: 'b', text: '7.642.905,16' },
    ])
    expect(parcel.mode).toBe('anchored')
    expect(analyse(parcel).layout.lonLat.every(Boolean)).toBe(true)
  })
  it('a typed rotation turns magnetic bearings', () => {
    const raw = documentOf(PLOT, { calculationNote: P('rumos magnéticos') })
    raw.legs = raw.legs.map((l) => leg(l.bearing!.text, l.distance!.text))
    expect(replay(raw, [{ type: 'options', patch: { rotationDeg: -20 } }]).parcel.legs[0]!.bearing!.value).toBeCloseTo(54.6656, 3)
  })
})

describe('exports', () => {
  const crs = { datum: 'SIRGAS2000', kind: 'utm', zone: 23, hemisphere: 'S' } as const
  const close = (lon: number, lat: number, [x, y]: [number, number]) => {
    const p = fromLonLat(crs, { lon, lat })
    expect(Math.hypot(p.x - x, p.y - y)).toBeLessThan(0.005)
  }
  it('GeoJSON has longitude first, a closed counterclockwise ring, and the right corners', () => {
    const g = JSON.parse(toGeoJson(input(documentOf(PLOT)))!)
    const ring: [number, number][] = g.features[0].geometry.coordinates[0]
    expect(ring).toHaveLength(13)
    expect(ring[0]).toEqual(ring[12])
    expect(ring.reduce((s, [x, y], i) => s + (i ? ring[i - 1]![0] * y - x * ring[i - 1]![1] : 0), 0)).toBeGreaterThan(0)
    PLOT.forEach((p, i) => close(...(g.features[i + 1].geometry.coordinates as [number, number]), p))
  })
  it('KML has the same corners and records open errors', () => {
    const kml = toKml(input(misread()))!
    const points = [...kml.matchAll(/<Point><coordinates>([-\d.]+),([-\d.]+)</g)].map((m) => [Number(m[1]), Number(m[2])] as const)
    points.forEach((p, i) => i !== 5 && close(p[0], p[1], PLOT[i]!))
    expect(kml).toContain('sem valor legal')
    expect(kml).toContain('1 erro(s)')
  })
  it('text from the document cannot break out of KML or run in a spreadsheet', () => {
    const raw = documentOf(PLOT)
    raw.vertices[0]!.label = P('</name><script>&"')
    raw.vertices[1]!.label = P('=HYPERLINK("http://x","y")')
    const kml = toKml(input(raw, [], { title: 'A & B <c>' }))!
    expect(kml).not.toContain('<script>')
    expect(kml).toContain('A &amp; B &lt;c&gt;')
    expect(toCsv(input(raw), 'full')).toContain(`"'=HYPERLINK(""http://x"",""y"")"`)
  })
  it('leaves neighbour names out unless asked', () => {
    const raw = documentOf(PLOT)
    raw.legs[0]!.neighbour = P('Fulano de Tal')
    for (const write of [toKml, toGeoJson, (i: ExportInput) => toCsv(i, 'full')]) {
      expect(write(input(raw))).not.toContain('Fulano')
      expect(write(input(raw, [], { includeNeighbours: true }))).toContain('Fulano')
    }
  })
  it('CSV keeps the two old layouts', () => {
    expect(toCsv(input(documentOf(PLOT)), 'ne')!.split('\r\n').slice(0, 2)).toEqual(['N,E', '7642905.16,412318.42'])
    expect(toCsv(input(documentOf(PLOT)), 'nome-long-lat')!.split('\r\n')[0]).toBe('NOME,LONG,LAT')
  })
  it('an unanchored plot only leaves as local metres', () => {
    const raw = documentOf(PLOT, { datum: null, meridianOrZone: null })
    raw.vertices = raw.vertices.map((v) => vertex(v.label!.text))
    const i = input(raw)
    expect([toKml(i), toGeoJson(i), toCsv(i, 'full'), toCsv(i, 'nome-long-lat')]).toEqual([null, null, null, null])
    expect(toCsv(i, 'local')).toContain('X_M,Y_M')
  })
})

test('a project opens to the same document, and junk is refused', () => {
  const edits: Edit[] = [{ type: 'field', vertexId: 'v6', field: 'b', text: '7.642.331,07' }, { type: 'options', patch: { zone: 23 } }]
  const text = saveProject({ title: 'T', reading: misread(), edits })
  const r = openProject(text)
  expect(r.ok && replay(r.project.reading, r.project.edits)).toEqual(replay(misread(), edits))
  expect(openProject('{')).toEqual({ ok: false, reason: 'not-json' })
  expect(openProject('{"a":1}')).toEqual({ ok: false, reason: 'not-a-project' })
  expect(openProject(text.replace('"version": 1', '"version": 9'))).toEqual({ ok: false, reason: 'newer-version' })
})
