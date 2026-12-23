import * as fc from 'fast-check'
import { describe, expect, it, test } from 'vitest'
import { analyse, headline } from '../../src/core/checks/index.ts'
import { fromLonLat, toLonLat } from '../../src/core/geo/crs.ts'
import { localPlane } from '../../src/core/geo/local.ts'
import { crossings, signedArea } from '../../src/core/geo/plane.ts'
import type { Crs } from '../../src/core/model/types.ts'
import { leg, P, parcelOf, reading, vertex } from './build.ts'

const dms = (d: number, m: number, s: number) => -(d + m / 60 + s / 3600)

test('UTM matches the coordinates IBGE publishes for its Brasília station (RBMC BRAZ)', () => {
  const p = fromLonLat({ datum: 'SIRGAS2000', kind: 'utm', zone: 23, hemisphere: 'S' }, { lon: dms(47, 52, 40.32834), lat: dms(15, 56, 50.91123) })
  expect(p.x).toBeCloseTo(191901.219, 2)
  expect(p.y).toBeCloseTo(8234747.34, 2)
})

test('the SAD69 shift moves a point by roughly 60 m, so ignoring it matters', () => {
  for (const [x, y, zone] of [[413498, 7642331, 23], [646175, 7518898, 22], [300000, 9000000, 24]] as const) {
    const sad: Crs = { datum: 'SAD69', kind: 'utm', zone, hemisphere: 'S' }
    const q = fromLonLat({ ...sad, datum: 'SIRGAS2000' }, toLonLat(sad, { x, y }))
    const d = Math.hypot(q.x - x, q.y - y)
    expect(d).toBeGreaterThan(55)
    expect(d).toBeLessThan(70)
  }
})

test('any point in Brazil survives the round trip in every zone and datum', () => {
  fc.assert(
    fc.property(fc.double({ min: 200000, max: 800000, noNaN: true }), fc.double({ min: 6300000, max: 9990000, noNaN: true }), fc.integer({ min: 18, max: 25 }), fc.constantFrom('SIRGAS2000', 'SAD69', 'WGS84'), (x, y, zone, datum) => {
      const crs: Crs = { datum: datum as Crs['datum'], kind: 'utm', zone, hemisphere: 'S' }
      const q = fromLonLat(crs, toLonLat(crs, { x, y }))
      expect(Math.hypot(q.x - x, q.y - y)).toBeLessThan(0.001)
    }),
  )
})

test('the local plane inverts', () => {
  const plane = localPlane({ lon: -44.8, lat: -17.2, h: 490 })
  const q = plane.toPlane({ ...plane.fromPlane({ x: 1234.5, y: -987.6 }), h: 490 })
  expect(q.x).toBeCloseTo(1234.5, 4)
  expect(q.y).toBeCloseTo(-987.6, 4)
})

test('crossing sides are found, neighbours are not', () => {
  const square = [{ x: 0, y: 0 }, { x: 10, y: 0 }, { x: 10, y: 10 }, { x: 0, y: 10 }]
  expect(signedArea(square)).toBe(100)
  expect(crossings(square)).toEqual([])
  expect(crossings([square[0]!, square[2]!, square[1]!, square[3]!])).toEqual([[0, 2]])
})

/**
 * Two parcels certified by INCRA, printed in the public monograph cited as source 2 of the plan.
 * Coordinates and measurements only.
 */
const CERTIFIED = {
  one: {
    area: '9,9656 ha', perimeter: '1.607,82 m',
    rows: `26,502 06,441 491,89 113°23' 25,24
25,718 06,767 492,68 138°48' 70,47
24,147 08,492 492,23 164°43' 35,09
23,834 09,593 492,11 227°34' 333,79
32,174 16,918 490,98 225°29' 11,93
32,462 17,190 491,61 226°12' 33,68
33,285 17,948 492,18 302°27' 466,45
46,609 09,807 493,12 74°26' 7,45
46,366 09,742 492,95 114°42' 124,25
42,545 11,431 492,75 71°57' 293,82
33,088 08,472 489,32 69°27' 174,04
27,571 06,486 491,71 87°29' 31,61`,
  },
  two: {
    area: '2,0465 ha', perimeter: '955,94 m',
    rows: `35,508 02,295 490,25 111°12' 334,63
24,948 06,233 492,24 136°27' 98,45
22,652 08,554 491,86 267°36' 10,29
23,000 08,568 492,33 298°47' 26,36
23,782 08,155 492,55 317°14' 70,18
25,395 06,479 492,45 287°22' 53,95
27,138 05,955 491,87 250°18' 171,35
32,599 07,833 489,44 333°13' 190,72`,
  },
}
describe('INCRA certified parcels', () => {
  test.each(Object.entries(CERTIFIED))('parcel %s gives the certified area and perimeter', (_, c) => {
    const rows = c.rows.split('\n').map((r) => r.split(' '))
    const parcel = parcelOf(
      reading({
        vertices: rows.map(([lon, lat, h], i) => vertex(`V-${i + 1}`, `-44°50'${lon}"`, `-17°15'${lat}"`, 'LONLAT', h)),
        legs: rows.map(([, , , az, d]) => leg(az, d)),
        meridianOrZone: null, area: P(c.area), perimeter: P(c.perimeter),
        calculationNote: P('Área (Sistema Geodésico Local). Azimutes geodésicos'),
      }),
    )
    const a = analyse(parcel)
    expect(a.measures.localHa!.toFixed(4)).toBe(parcel.statedAreaHa!.value!.toFixed(4))
    expect(a.legs.reduce((s, l) => s + l.distance!, 0)).toBeCloseTo(parcel.statedPerimeterM!.value!, 1)
    for (const id of ['segments', 'area', 'perimeter', 'closure', 'reference', 'shape', 'crossing'] as const) {
      expect(headline(a.findings, id), id).toMatchObject({ level: 'ok' })
    }
  })
  it('would miss the certified area on the UTM grid, so the declared method matters', () => {
    const rows = CERTIFIED.one.rows.split('\n').map((r) => r.split(' '))
    const parcel = parcelOf(reading({ vertices: rows.map(([lon, lat, h], i) => vertex(`${i}`, `-44°50'${lon}"`, `-17°15'${lat}"`, 'LONLAT', h)), meridianOrZone: null }))
    expect(analyse(parcel).measures.utmHa!.toFixed(4)).toBe('9.9562')
  })
})
