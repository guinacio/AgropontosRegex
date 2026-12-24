/** One test for each defect the review of v2 found in the core. */
import { describe, expect, it, test } from 'vitest'
import { analyse, headline, details } from '../../src/core/checks/index.ts'
import { editText, optionsPatch, readField, replay, type Edit } from '../../src/core/edit/edits.ts'
import { openProject, saveProject } from '../../src/core/export/project.ts'
import { fromLonLat, toLonLat } from '../../src/core/geo/crs.ts'
import { localPlane } from '../../src/core/geo/local.ts'
import { azimuth, distance } from '../../src/core/geo/plane.ts'
import { formatNumber } from '../../src/core/model/format.ts'
import { MAX_TEXT } from '../../src/core/model/schema.ts'
import type { Crs, RawReading } from '../../src/core/model/types.ts'
import { formatAzimuth, formatDms } from '../../src/core/parse/angle.ts'
import { readPoints } from '../../src/core/parse/points.ts'
import { parseZone } from '../../src/core/parse/reference.ts'
import { documentOf, leg, P, parcelOf, PLOT, vertex } from './build.ts'

const UTM: Crs = { datum: 'SIRGAS2000', kind: 'utm', zone: 23, hemisphere: 'S' }
const stated = { area: P('148,7534 ha'), perimeter: P('4.758,20 m') }
const level = (raw: RawReading, id: 'segments' | 'area' | 'perimeter' | 'closure' | 'shape', options = {}) => headline(analyse(parcelOf(raw, options)).findings, id)
const next = <T>(xs: readonly T[], i: number) => xs[(i + 1) % xs.length]!

/** The same plot in latitude and longitude, with bearings from true north or from the grid. */
function geographic(north: 'geodetic' | 'plane', patch: Partial<RawReading> = {}): RawReading {
  const ll = PLOT.map(([x, y]) => toLonLat(UTM, { x, y }))
  return documentOf(PLOT, {
    vertices: ll.map((p, i) => vertex(`P-${i + 1}`, formatDms(p.lat, 3), formatDms(p.lon, 3), 'LATLON')),
    legs: ll.map((p, i) => {
      const local = localPlane({ ...p, h: 0 }).toPlane({ ...next(ll, i), h: 0 })
      const [a, b] = [PLOT[i]!, next(PLOT, i)].map(([x, y]) => ({ x, y })) as [{ x: number; y: number }, { x: number; y: number }]
      return leg(formatAzimuth(north === 'plane' ? azimuth(a, b) : azimuth({ x: 0, y: 0 }, local)), formatNumber(distance({ x: 0, y: 0 }, local), 2))
    }),
    calculationNote: null,
    ...patch,
  })
}
const traverse = (patch: Partial<RawReading> = {}) => {
  const d = documentOf(PLOT, stated)
  return { ...d, vertices: d.vertices.map((v, i) => (i === 0 ? v : vertex(v.label!.text))), ...patch }
}

describe('one coarse coordinate', () => {
  it('does not excuse the others', () => {
    const raw = documentOf(PLOT, stated)
    raw.vertices[5]!.first = P('7.642.332,07')
    raw.vertices[1]!.first = P('7.643.022')
    expect(level(raw, 'segments').level).toBe('error')
  })
  it('is pointed out in latitude and longitude, and proves nothing', () => {
    const raw = geographic('geodetic', stated)
    expect(level(raw, 'segments').level).toBe('ok')
    raw.vertices[5]!.first = P(`-21°19'`)
    raw.vertices[2]!.second = P(`-44°50'26,502"`)
    expect(level(raw, 'segments').level).toBe('error')
    expect(details(analyse(parcelOf(raw)).findings, 'shape').map((d) => d.messageKey)).toEqual(['shape.precision'])
    expect(level(raw, 'area').messageKey).toBe('area.coarse')
  })
})

test('a traverse whose start cannot be read is drawn without a position', () => {
  const raw = traverse()
  raw.vertices[0]!.first = P('7.6?2.905,16', 'unreadable')
  const p = parcelOf(raw)
  expect(p.mode).toBe('unanchored')
  expect(analyse(p).layout.points.every(Boolean)).toBe(true)
})

test.each([
  ['UTM, SAD69, fuso 23S', 23], ['UTM WGS84, fuso 22S', 22], ['UTM/SAD-69 MC 45°', 23], ['UTM 24S', 24], ['UTM WGS84', undefined],
])('%s is zone %s', (t, zone) => expect(parseZone(t)).toMatchObject({ conflict: false, ...(zone && { zone }) }))
test('a datum is never a zone', () => expect(parseZone('UTM WGS84').zone).toBeUndefined())

describe('saved projects', () => {
  it('a cleared setting stays cleared', () => {
    const raw = documentOf(PLOT)
    const edits: Edit[] = [{ type: 'options', patch: optionsPatch({ rotationDeg: -20, zone: 22 }) }, { type: 'options', patch: optionsPatch({}) }]
    const r = openProject(saveProject({ title: 'T', reading: raw, edits, turns: { 2: 1 } }))
    expect(r.ok && replay(r.project.reading, r.project.edits)).toEqual(replay(raw, []))
    expect(r.ok && r.project.turns).toEqual({ 2: 1 })
  })
  it('the longest text that can be typed can be opened again', () => {
    const edits: Edit[] = [{ type: 'field', vertexId: 'v1', field: 'neighbour', text: 'a'.repeat(MAX_TEXT) }]
    expect(openProject(saveProject({ title: 'T'.repeat(400), reading: documentOf(PLOT), edits })).ok).toBe(true)
  })
})

test('any pasted list that is accepted can be saved and opened again', () => {
  const long = `${'P'.repeat(MAX_TEXT + 1)};412318,42;7642905,16`
  const many = Array.from({ length: 5001 }, (_, i) => `P${i};412318,42;7642905,16`).join('\n')
  for (const pasted of [readPoints(`P1;412318,42;7642905,16\n${long}`), readPoints(many)]) {
    expect(pasted.skipped).toHaveLength(1)
    expect(openProject(saveProject({ title: 'T', reading: pasted.reading, edits: [] })).ok).toBe(true)
  }
})

describe('a list that does not say it closes', () => {
  it('gets no extra corner', () => {
    expect(parcelOf(documentOf(PLOT, { ...stated, returnsToStart: false })).vertices).toHaveLength(12)
    const open = traverse({ returnsToStart: false })
    expect(parcelOf({ ...open, legs: [...open.legs.slice(0, 11), leg()] }).vertices).toHaveLength(12)
    expect(parcelOf(open).vertices).toHaveLength(13)
  })
  it('gets no extra corner when it ends by naming a common word again', () => {
    const marks = (n: number) => Array.from({ length: n }, () => vertex('marco'))
    const legs = [leg('10°', '50,00'), leg('100°', '60,00'), leg('190°', '50,00'), leg('280°', '60,00')]
    // What the page reader returns when the text goes back to the first "marco".
    const closed = parcelOf(documentOf([], { vertices: marks(5), legs: [...legs, leg()], returnsToStart: true }))
    expect([closed.vertices.length, closed.returnsToStart]).toEqual([4, true])
    // Without that, the last "marco" is one more corner like the others.
    const open = parcelOf(documentOf([], { vertices: marks(5), legs: [...legs, leg()], returnsToStart: false }))
    expect([open.vertices.length, open.returnsToStart]).toEqual([5, false])
  })
  describe('when the last corner has only a description', () => {
    const legs = [leg('10°', '50,00'), leg('100°', '60,00'), leg('190°', '50,00'), leg('280°', '60,00')]
    const START = 'marco de madeira cravado na barra do córrego'
    const ending = (last: RawReading['vertices'][number], patch: Partial<RawReading> = {}, start = START) =>
      parcelOf(documentOf([], { vertices: [vertex(start), vertex('outro marco'), vertex('outro marco'), vertex('outro marco'), last], legs: [...legs, leg()], ...patch }))

    it.each([
      'marco onde teve início', 'ponto de partida', 'PONTO INICIAL', 'marco do começo', 'marco onde começou', 'ponto de início desta descrição',
      'marco inicial, cravado na barra do córrego', 'onde teve início a presente descrição',
    ])('"%s" is the first corner again', (label) => {
      const p = ending(vertex(label))
      expect([p.vertices.length, p.returnsToStart]).toEqual([4, true])
    })
    it('a number the first corner also has does not make it another one', () => {
      expect(ending(vertex('marco 1, onde teve início'), {}, 'marco nº 01').vertices).toHaveLength(4)
    })
    it.each([
      'marco cravado na cerca', 'marco no início da estrada', 'marco onde começa a cerca', 'marco junto ao ponto de partida', 'marco 5, a 20 m do marco inicial', 'marco da Fazenda Partida',
    ])('"%s" is one more corner', (label) => expect(ending(vertex(label)).vertices).toHaveLength(5))
    it('stays a corner when it has a coordinate, a stretch after it, or a document that does not close', () => {
      const back = 'marco onde teve início'
      expect(ending(vertex(back, '7.642.905,16', '412.318,42')).vertices).toHaveLength(5)
      expect(ending(vertex(back), { legs: [...legs, leg('300°', '10,00')] }).vertices).toHaveLength(5)
      expect(ending(vertex(back), { returnsToStart: false }).vertices).toHaveLength(5)
    })
  })
  it('counts a last stretch that only follows a stream', () => {
    const vertices = ['1', '2', '3'].map((n) => vertex(n))
    const legs = [leg('10°', '50,00'), leg('100°', '60,00'), leg(undefined, undefined, { follows: 'watercourse' })]
    expect(parcelOf(documentOf([], { vertices, legs, returnsToStart: false })).vertices).toHaveLength(4)
  })
  it('keeps a last row that repeats the first name somewhere else', () => {
    const rows = (last: string) => readPoints(`P1;412318,42;7642905,16\nP2;412742,87;7643021,55\nP3;413106,31;7642874,90\n${last}`).reading
    expect(parcelOf(rows('P1;412318,42;7642905,16')).vertices).toHaveLength(3)
    const moved = rows('P1;412368,42;7642905,16')
    expect(parcelOf(moved).vertices).toHaveLength(4)
    expect(level(moved, 'closure').messageKey).toBe('closure.moved')
  })
})

describe('opening a cell and closing it changes nothing', () => {
  const again = (raw: RawReading, edits: Edit[], field: 'bearing' | 'distance') => {
    const s = replay(raw, edits)
    const v = s.parcel.legs[0]![field]!
    return [v.value!, readField(s, raw, field, editText(s, raw, field, v))!.value] as const
  }
  it('with a rotation', () => {
    const [a, b] = again(documentOf(PLOT), [{ type: 'options', patch: { rotationDeg: -20 } }, { type: 'field', vertexId: 'v1', field: 'bearing', text: `74°39'56"` }], 'bearing')
    expect(b).toBeCloseTo(a, 6)
  })
  it('with a decimal point', () => {
    const [a, b] = again(documentOf(PLOT), [{ type: 'options', patch: { decimal: 'dot' } }, { type: 'field', vertexId: 'v1', field: 'distance', text: '331.250' }], 'distance')
    expect([a, b]).toEqual([331.25, 331.25])
  })
})

test('grid bearings beside latitude and longitude are compared on the grid', () => {
  const said = geographic('plane', { calculationNote: P('azimutes planos, projeção UTM') })
  expect(level(said, 'segments').level).toBe('ok')
  expect(level(geographic('plane'), 'segments').level).toBe('ok')
  const walked = { ...said, vertices: said.vertices.map((v, i) => (i === 0 ? v : vertex(v.label!.text))) }
  expect(level(walked, 'closure').values.gap as number).toBeLessThan(0.3)
})

describe('traverses', () => {
  it('a gap makes the area incomparable, and the perimeter adds the printed lengths', () => {
    const raw = traverse()
    raw.legs[4] = leg(raw.legs[4]!.bearing!.text, '186,63')
    expect(level(raw, 'area').messageKey).toBe('area.gap')
    expect(level(raw, 'perimeter').values.calculated).toBeCloseTo(4658.2, 1)
  })
  it('without a position, geodetic bearings are walked as they are', () => {
    const raw = traverse({ calculationNote: P('azimutes geodésicos') })
    raw.vertices[0] = vertex('P-01')
    expect(level(raw, 'area').level).toBe('ok')
  })
})

describe('pasted points', () => {
  it('refuses commas that could be decimals', () => {
    expect(readPoints('P1,412318,42,7642905,16')).toMatchObject({ count: 0, skipped: ['P1,412318,42,7642905,16'] })
    expect(readPoints('P1, 412.318,42, 7.642.905,16').reading.vertices[0]).toMatchObject({ first: { text: '412.318,42' }, second: { text: '7.642.905,16' } })
    expect(readPoints('1,412318,7642905').count).toBe(1)
    for (const line of ['P1,412.318,42,7.642.905,16', 'P.1,412318,42,7642905,16', 'P1,-44,8406,-17,2517']) expect(readPoints(line)).toMatchObject({ count: 0, skipped: [line] })
    expect(readPoints('P1,412318.42,7642905.16,850.5').reading.vertices[0]).toMatchObject({ first: { text: '412318.42' }, second: { text: '7642905.16' } })
  })
  it('follows the axis letters', () => {
    const v = parcelOf(readPoints(`P1;17°15'06,441" S;44°50'26,502" O\nP2;17°15'07" S;44°50'27" O`).reading).vertices[0]!
    expect([v.a!.value, v.b!.value].map((x) => Math.round(x!))).toEqual([-45, -17])
    const w = parcelOf(readPoints('P1;17,251789 S;44,840695 O').reading).vertices[0]!
    expect([w.a!.value, w.b!.value]).toEqual([-44.840695, -17.251789])
    const u = parcelOf(readPoints('P1;7.642.905,16 N;412.318,42 E').reading)
    expect(u.crs.kind).toBe('utm')
  })
  it('asks for the order north of the equator', () => {
    expect(readPoints('500000;300000').needsOrder).toBe(true)
    expect(readPoints('500000;300000', 'EN').needsOrder).toBe(false)
    expect(readPoints('412318,42;7642905,16').needsOrder).toBe(false)
    expect(parcelOf(readPoints('500000;300000', 'EN').reading).vertices[0]!.a!.value).toBe(500000)
  })
})

test('moving a corner and back restores its measurements', () => {
  const raw = documentOf(PLOT, stated)
  const there: Edit = { type: 'move', vertexId: 'v3', by: 1 }
  expect(replay(raw, [there]).parcel.legs[1]!.bearing).toBeNull()
  expect(replay(raw, [there, { ...there, by: -1 }]).parcel).toEqual(replay(raw, []).parcel)
})

test('SAD69 lies north-east of SIRGAS 2000, so the shift goes south-west', () => {
  const sad: Crs = { ...UTM, datum: 'SAD69' }
  const q = fromLonLat(UTM, toLonLat(sad, { x: 413498, y: 7642331 }))
  // From the published parameters: east = -sin(lon) dX + cos(lon) dY, near longitude -45.
  expect(q.x - 413498).toBeCloseTo(-45, 0)
  expect(q.y - 7642331).toBeCloseTo(-45, 0)
})
