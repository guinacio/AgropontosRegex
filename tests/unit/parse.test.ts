import { describe, expect, it, test } from 'vitest'
import { detectMark, markOf, parseDecimal } from '../../src/core/parse/decimal.ts'
import { formatAzimuth, formatDms, parseBearing, parseGeographic } from '../../src/core/parse/angle.ts'
import { parseArea } from '../../src/core/parse/area.ts'
import { parseCalculation, parseDatum, parseZone } from '../../src/core/parse/reference.ts'
import { readPoints } from '../../src/core/parse/points.ts'

describe('decimals', () => {
  test.each([
    ['7.642.905,16', 7642905.16, 0.01],
    ['N 7.642.905,16 m', 7642905.16, 0.01],
    ['7826388.93', 7826388.93, 0.01],
    ['7,826,388.93 m', 7826388.93, 0.01],
    ['E= 412318,4', 412318.4, 0.1],
    ['7 642 905,16', 7642905.16, 0.01],
    ['71,84 metros', 71.84, 0.01],
    ['412318', 412318, 1],
    ['-12,5', -12.5, 0.1],
    ['1.607,82 m', 1607.82, 0.01],
  ])('%s', (text, value, step) => {
    const r = parseDecimal(text)!
    expect(r.value).toBeCloseTo(value, 6)
    expect(r.step).toBeCloseTo(step, 9)
  })
  test.each(['7.64Z.905,16', '7.642.9O5,16', '', 'm', '7.6421.905,16', '7,642,905,16.2.1', '1,2,3.4,5'])('refuses %s', (t) => expect(parseDecimal(t)).toBeNull())
  it('uses the document mark only for ambiguous numbers', () => {
    expect(markOf('1.607')).toBeNull()
    expect(parseDecimal('1.607', 'comma')!.value).toBe(1607)
    expect(parseDecimal('1.607', 'dot')!.value).toBe(1.607)
    expect(detectMark(['7826388.93', '399433.39', '1.607'])).toBe('dot')
    expect(detectMark(['1.607'])).toBe('comma')
  })
})

describe('bearings', () => {
  test.each([
    [`74°39'56"`, 74 + 39 / 60 + 56 / 3600, 1 / 3600],
    [`124°52'31.01''`, 124 + 52 / 60 + 31.01 / 3600, 0.01 / 3600],
    [`113°23'`, 113 + 23 / 60, 1 / 60],
    [`Azimute de 90°02’18”`, 90 + 2 / 60 + 18 / 3600, 1 / 3600],
    ['77° SO', 257, 1],
    ['85° NO', 275, 1],
    [`N 45°30' E`, 45.5, 1 / 60],
    [`S 10° L`, 170, 1],
    [`SE 30°15'`, 149.75, 1 / 60],
    [`N 12º O`, 348, 1],
    [`360°00'00"`, 0, 1 / 3600],
  ])('%s', (text, value, step) => {
    const r = parseBearing(text)
    expect(r.ok && r.value).toBeCloseTo(value, 8)
    expect(r.ok && r.step).toBeCloseTo(step, 10)
  })
  test.each([
    [`190013'33"`, 'unreadable'],
    ['779S0', 'unreadable'],
    [`74°61'00"`, 'minutes'],
    [`74°10'75"`, 'seconds'],
    [`374°10'15"`, 'azimuth'],
    ['95° SO', 'rumo'],
  ])('refuses %s', (text, problem) => expect(parseBearing(text)).toEqual({ ok: false, problem }))
})

describe('latitude and longitude', () => {
  it('reads SIGEF style, letters and decimal degrees', () => {
    const lon = parseGeographic(`-44°50'26,502"`, 'longitude')
    expect(lon.ok && lon.value).toBeCloseTo(-(44 + 50 / 60 + 26.502 / 3600), 10)
    const lat = parseGeographic(`17°15'06,441" S`, 'latitude')
    expect(lat.ok && lat.value).toBeCloseTo(-17.2517892, 6)
    const west = parseGeographic(`44°50'26" O`, 'longitude')
    expect(west.ok && west.value).toBeLessThan(0)
    const dec = parseGeographic('-44.840695', 'longitude')
    expect(dec.ok && dec.value).toBe(-44.840695)
  })
  it('refuses a letter from the other axis', () => expect(parseGeographic(`44°50'26" S`, 'longitude').ok).toBe(false))
})

test('formats round trip and carry over', () => {
  expect(formatDms(-44.8406950, 3)).toBe(`-44°50'26,502"`)
  expect(formatAzimuth(359.99999)).toBe(`0°00'00"`)
  expect(formatAzimuth(113.38, 1 / 60)).toBe(`113°23'`)
  expect(formatAzimuth(59.999999)).toBe(`60°00'00"`)
})

describe('area', () => {
  test.each([
    ['148,7534 ha', 148.7534],
    ['12 ha 34 a 56 ca', 12.3456],
    ['3.63.00 ha', 3.63],
    ['10.000,00 m²', 1],
    ['9,9656 hectares', 9.9656],
  ])('%s', (t, v) => {
    const r = parseArea(t, 'comma')
    expect(r.ok && r.value).toBeCloseTo(v, 8)
  })
  it('asks which alqueire', () => {
    expect(parseArea('12,5 alqueires', 'comma')).toEqual({ ok: false, problem: 'alqueire' })
    const r = parseArea('12,5 alqueires', 'comma', 2.42)
    expect(r.ok && r.value).toBeCloseTo(30.25, 8)
  })
})

describe('reference', () => {
  test.each([
    ['SIRGAS 2000', 'SIRGAS2000'], ['Sad 69', 'SAD69'], ['WGS-84', 'WGS84'], ['Córrego Alegre', 'UNSUPPORTED'], ['SAD-69/96', 'SAD69'], ['', 'UNKNOWN'],
  ])('%s', (t, d) => expect(parseDatum(t)).toBe(d))
  it('reads zone and meridian together', () => {
    expect(parseZone('Meridiano Central 45° WGr, fuso 23S')).toEqual({ zone: 23, hemisphere: 'S', meridian: -45, conflict: false })
    expect(parseZone('Meridiano Central -39')).toMatchObject({ zone: 24, meridian: -39, conflict: false })
    expect(parseZone('Meridiano Central 51° WGr, fuso 23S').conflict).toBe(true)
    expect(parseZone('fuso 22 N')).toMatchObject({ zone: 22, hemisphere: 'N' })
    expect(parseZone('zona 23K')).toMatchObject({ zone: 23, hemisphere: 'S' })
  })
  it('reads the calculation note', () => {
    expect(parseCalculation('Todos os azimutes e distâncias, área e perímetro foram calculados no plano de projeção UTM')).toEqual({ bearingKind: 'plane', areaMethod: 'utm' })
    expect(parseCalculation('Área (Sistema Geodésico Local). Azimutes: Azimutes geodésicos')).toEqual({ bearingKind: 'geodetic', areaMethod: 'local' })
    expect(parseCalculation('rumos magnéticos').bearingKind).toBe('magnetic')
  })
})

describe('pasted points', () => {
  const xy = (t: string) => readPoints(t).reading.vertices.map((v) => [v.label!.text, v.first!.text, v.second!.text])
  it('takes Brazilian, American and old CSV layouts', () => {
    expect(xy('P1;412318,42;7642905,16\nP2;412742,87;7643021,55')).toEqual([['P1', '412318,42', '7642905,16'], ['P2', '412742,87', '7643021,55']])
    expect(xy('P1 412.318,42 7.642.905,16')).toEqual([['P1', '412.318,42', '7.642.905,16']])
    expect(xy('N,E\n7642905.16,412318.42')).toEqual([['1', '7642905.16', '412318.42']])
    expect(readPoints('N,E\n7642905.16,412318.42').reading.vertices[0]!.order).toBe('NE')
    expect(xy(`NOME;LONG;LAT\nA;-44°50'26,502";-17°15'06,441"`)).toHaveLength(1)
  })
  it('reports lines it could not use', () => expect(readPoints('P1;1;2\nhello there').skipped).toEqual(['hello there']))
})
