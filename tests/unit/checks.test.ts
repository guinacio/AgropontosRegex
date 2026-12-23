import * as fc from 'fast-check'
import { describe, expect, it, test } from 'vitest'
import { analyse, details, headline, noFacts } from '../../src/core/checks/index.ts'
import { suggestionKey } from '../../src/core/checks/context.ts'
import { step, type XY } from '../../src/core/geo/plane.ts'
import { documentOf, leg, P, parcelOf, PLOT, reading, vertex } from './build.ts'

const stated = { area: P('148,7534 ha'), perimeter: P('4.758,20 m') }
const good = () => documentOf(PLOT, stated)
const level = (a: ReturnType<typeof analyse>) => Object.fromEntries(a.findings.toReversed().map((f) => [f.check, f.level]))
const misread = (i: number, key: 'first' | 'second', text: string) => {
  const raw = good()
  raw.vertices[i]![key] = P(text)
  return raw
}

test('a clean document passes every check', () => {
  const a = analyse(parcelOf(good()))
  expect(level(a)).toMatchObject({ segments: 'ok', area: 'ok', perimeter: 'ok', closure: 'ok', reference: 'ok', shape: 'ok', crossing: 'ok', legibility: 'ok' })
})

describe('one digit misread, 331 as 381', () => {
  const raw = misread(5, 'first', '7.642.381,07')
  const a = analyse(parcelOf(raw))
  it('names the vertex and offers the one digit that fits', () => {
    expect(headline(a.findings, 'segments')).toMatchObject({ level: 'error', vertexIds: ['v6'], values: { failed: 2, total: 12 } })
    const [d] = details(a.findings, 'segments')
    expect(d).toMatchObject({ vertexIds: ['v6'], suggestion: { vertexId: 'v6', field: 'b', text: '7.642.331,07' } })
    expect(d!.values.offsetM).toBeCloseTo(50, 6)
  })
  it('area alone would hardly notice', () => {
    expect(headline(a.findings, 'area')).toMatchObject({ level: 'attention' })
    expect(headline(a.findings, 'area').values.percent).toBeLessThan(0.1)
  })
  it('stops offering what the user refused, and keeps the error', () => {
    const s = details(a.findings, 'segments')[0]!.suggestion!
    const again = analyse(parcelOf(raw), { ...noFacts, dismissed: [suggestionKey(s)] })
    expect(details(again.findings, 'segments')[0]!.suggestion).toBeUndefined()
    expect(headline(again.findings, 'segments').level).toBe('error')
  })
})

test('any single wrong digit larger than the tolerance is flagged at its vertex', () => {
  fc.assert(
    fc.property(fc.integer({ min: 0, max: 11 }), fc.constantFrom('first', 'second'), fc.integer({ min: 0, max: 20 }), fc.integer({ min: 1, max: 9 }), (i, key, at, add) => {
      const raw = good()
      const field = raw.vertices[i]![key as 'first' | 'second']!
      const spots = [...field.text].flatMap((c, k) => (/\d/.test(c) ? [k] : []))
      const k = spots[at % spots.length]!
      const text = field.text.slice(0, k) + ((Number(field.text[k]) + add) % 10) + field.text.slice(k + 1)
      raw.vertices[i]![key as 'first' | 'second'] = P(text)
      const before = parcelOf(good()).vertices[i]!
      const after = parcelOf(raw).vertices[i]!
      const moved = Math.hypot(after.a!.value! - before.a!.value!, after.b!.value! - before.b!.value!)
      fc.pre(moved > 0.1)
      const h = headline(analyse(parcelOf(raw)).findings, 'segments')
      expect(h.level).toBe('error')
      expect(h.vertexIds).toContain(`v${i + 1}`)
    }),
    { numRuns: 200 },
  )
})

test('a suggestion, when given, is always the true digit', () => {
  fc.assert(
    fc.property(fc.integer({ min: 0, max: 11 }), fc.constantFrom('first', 'second'), fc.integer({ min: 0, max: 20 }), fc.integer({ min: 1, max: 9 }), (i, key, at, add) => {
      const raw = good()
      const truth = raw.vertices[i]![key as 'first' | 'second']!.text
      const spots = [...truth].flatMap((c, k) => (/\d/.test(c) ? [k] : []))
      const k = spots[at % (spots.length - 2)]!
      raw.vertices[i]![key as 'first' | 'second'] = P(truth.slice(0, k) + ((Number(truth[k]) + add) % 10) + truth.slice(k + 1))
      for (const d of details(analyse(parcelOf(raw)).findings, 'segments')) if (d.suggestion) expect(d.suggestion.text).toBe(truth)
    }),
    { numRuns: 100 },
  )
})

test('a wrong printed distance blames the segment, not a coordinate', () => {
  const raw = good()
  raw.legs[2]!.distance = P('298,07')
  const d = details(analyse(parcelOf(raw)).findings, 'segments')
  expect(d).toHaveLength(1)
  expect(d[0]).toMatchObject({ messageKey: 'segments.leg', vertexIds: ['v3', 'v4'] })
})

describe('area and perimeter', () => {
  it('is attention below 0,5% and error above', () => {
    expect(headline(analyse(parcelOf({ ...good(), area: P('149,2000 ha') })).findings, 'area').level).toBe('attention')
    expect(headline(analyse(parcelOf({ ...good(), area: P('150,7534 ha') })).findings, 'area').level).toBe('error')
  })
  it('shows both methods when the document names none', () => {
    const v = headline(analyse(parcelOf({ ...good(), calculationNote: null })).findings, 'area').values
    expect(v.local).toBeDefined()
    expect(v.utm).toBeDefined()
  })
  it('asks about alqueires', () => {
    expect(headline(analyse(parcelOf({ ...good(), area: P('61,47 alqueires') })).findings, 'area').messageKey).toBe('area.alqueire')
    expect(headline(analyse(parcelOf({ ...good(), area: P('61,47 alqueires') }, { alqueireHa: 2.42 })).findings, 'area').level).toBe('ok')
  })
  it('flags a perimeter that does not add up', () => expect(headline(analyse(parcelOf({ ...good(), perimeter: P('4.785,20 m') })).findings, 'perimeter').level).toBe('attention'))
})

describe('reference', () => {
  const key = (patch: object, options = {}, facts = {}) => {
    const raw = { ...good(), ...patch }
    return headline(analyse(parcelOf(raw, options), { ...noFacts, meridianOrZone: raw.meridianOrZone, ...facts }).findings, 'reference').messageKey
  }
  it('needs a datum it knows and a zone', () => {
    expect(key({ datum: null })).toBe('reference.datumMissing')
    expect(key({ datum: P('Córrego Alegre') })).toBe('reference.datumUnsupported')
    expect(key({ meridianOrZone: null })).toBe('reference.zoneMissing')
    expect(key({ meridianOrZone: null }, { zone: 23 })).toBe('reference.utm')
    expect(key({ datum: P('SAD 69') })).toBe('reference.shifted')
  })
  it('notices a zone that contradicts the meridian, until the user settles it', () => {
    const p = { meridianOrZone: P('Meridiano Central 51° WGr, fuso 23S') }
    expect(key(p)).toBe('reference.zoneConflict')
    expect(key(p, { zone: 22 }, { zoneConfirmed: true })).toBe('reference.utm')
  })
  it('notices a plot that lands outside Brazil', () => expect(key({ meridianOrZone: P('fuso 18S'), vertices: documentOf(PLOT.map(([x, y]) => [x - 200000, y])).vertices })).toBe('reference.outside'))
  it('places nothing when the datum is not supported', () => {
    expect(analyse(parcelOf({ ...good(), datum: P('Córrego Alegre') })).layout.lonLat.every((p) => p === null)).toBe(true)
  })
})

describe('number shape', () => {
  it('flags a lost digit and an impossible angle', () => {
    const raw = misread(3, 'second', '41.391,76')
    raw.legs[0]!.bearing = P(`74°69'56"`)
    const keys = details(analyse(parcelOf(raw)).findings, 'shape').map((d) => d.messageKey)
    expect(keys).toContain('shape.digits')
    expect(keys).toContain('shape.minutes')
  })
  it('keeps the printed text of what it could not read, and never invents a number', () => {
    const v = parcelOf(misread(0, 'first', '7.6?2.905,16')).vertices[0]!
    expect(v.b).toMatchObject({ value: null, source: { text: '7.6?2.905,16' } })
  })
  it('accepts coordinates on both sides of a power of ten', () => {
    const plot = PLOT.map(([x, y]) => [x, y - 7642331 + 10_000_000 - 200] as [number, number]).map(([x, y]) => [x, y] as [number, number])
    const a = analyse(parcelOf(documentOf(plot)))
    expect(headline(a.findings, 'shape').level).toBe('ok')
  })
})

test('crossing sides and repeated corners', () => {
  const swapped = [...PLOT]
  ;[swapped[2], swapped[3]] = [swapped[3]!, swapped[2]!]
  swapped[8] = swapped[7]!
  const keys = analyse(parcelOf(documentOf(swapped))).findings.map((f) => f.messageKey)
  expect(keys).toContain('crossing.repeated')
  const bow = analyse(parcelOf(documentOf([PLOT[0]!, PLOT[6]!, PLOT[3]!, PLOT[9]!])))
  expect(headline(bow.findings, 'crossing').level).toBe('error')
  expect(headline(bow.findings, 'area').messageKey).toBe('area.crossing')
})

test('legibility listens to the reader and to the text layer', () => {
  const raw = good()
  raw.vertices[8]!.second = P('412.894,37', 'doubtful')
  const text = [...raw.vertices.flatMap((v) => [v.first!.text, v.second!.text]), ...raw.legs.flatMap((l) => [l.bearing!.text, l.distance!.text])].join(' ')
  const clean = analyse(parcelOf(raw), { ...noFacts, textLayer: { 1: text } })
  expect(details(clean.findings, 'legibility').map((d) => d.vertexIds)).toEqual([['v9']])
  raw.vertices[1]!.first = P('7.643.027,55')
  const other = analyse(parcelOf(raw), { ...noFacts, textLayer: { 1: text } })
  expect(details(other.findings, 'legibility').map((d) => d.messageKey)).toEqual(['legibility.textLayer', 'legibility.doubtful'])
})

describe('traverses', () => {
  const corners: XY[] = PLOT.map(([x, y]) => ({ x, y }))
  const raw = (patch = {}) => {
    const d = documentOf(PLOT, stated)
    return { ...d, vertices: d.vertices.map((v, i) => (i === 0 ? v : vertex(v.label!.text))), ...patch }
  }
  it('walks from the anchor and closes', () => {
    const p = parcelOf(raw())
    expect(p.mode).toBe('anchored')
    const a = analyse(p)
    a.layout.points.forEach((q, i) => expect(Math.hypot(q!.x - corners[i]!.x, q!.y - corners[i]!.y)).toBeLessThan(0.05))
    expect(level(a)).toMatchObject({ closure: 'ok', area: 'ok', perimeter: 'ok', reference: 'ok', segments: 'not-applicable' })
  })
  it('reports the gap when a leg is wrong', () => {
    const d = raw()
    d.legs[4] = leg(d.legs[4]!.bearing!.text, '386,63')
    const h = headline(analyse(parcelOf(d)).findings, 'closure')
    expect(h.level).toBe('error')
    expect(h.values.gap).toBeCloseTo(100, 0)
  })
  it('draws an unanchored plot, places it nowhere, and draws one missing leg as assumed', () => {
    const d = { ...raw(), datum: null, meridianOrZone: null }
    d.vertices = d.vertices.map((v) => vertex(v.label!.text))
    d.legs[7] = leg(undefined, '389,12', { follows: 'watercourse' })
    const p = parcelOf(d)
    const a = analyse(p)
    expect(p.mode).toBe('unanchored')
    expect(a.layout.points.every(Boolean)).toBe(true)
    expect(a.layout.lonLat.every((q) => q === null)).toBe(true)
    expect(a.layout.assumedLegs).toEqual([7])
    expect(headline(a.findings, 'closure').messageKey).toBe('closure.assumed')
    expect(headline(a.findings, 'reference').level).toBe('not-applicable')
  })
  it('leaves points out when two legs are missing', () => {
    const d = raw()
    d.legs[3] = leg()
    d.legs[7] = leg()
    expect(analyse(parcelOf(d)).layout.points.filter((p) => p === null)).toHaveLength(4)
  })
  it('gets closer to the truth than the printed degree would suggest', () => {
    const p = step({ x: 0, y: 0 }, 257, 511.5)
    expect(p.x).toBeLessThan(0)
    expect(p.y).toBeLessThan(0)
  })
})

test('an empty reading does not break anything', () => {
  const a = analyse(parcelOf(reading({ datum: null, meridianOrZone: null, calculationNote: null, returnsToStart: false })))
  expect(a.findings.every((f) => f.level !== 'ok')).toBe(true)
})
