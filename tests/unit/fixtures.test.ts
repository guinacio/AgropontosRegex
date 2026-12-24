import { readdirSync, readFileSync } from 'node:fs'
import { describe, expect, it, test } from 'vitest'
import { analyse, countLevel, details, headline, noFacts } from '../../src/core/checks/index.ts'
import { replay } from '../../src/core/edit/edits.ts'
import { toKml } from '../../src/core/export/kml.ts'
import { documentMark } from '../../src/core/parse/interpret.ts'
import { parseRecording, recordedReader } from '../../src/reader/recorded/index.ts'

const root = new URL('../../fixtures/', import.meta.url)
const load = (id: string, file: string) => JSON.parse(readFileSync(new URL(`${id}/${file}`, root), 'utf8'))
const open = (id: string, file = 'reading.json') => {
  const { reading } = parseRecording(load(id, file))
  const { parcel } = replay(reading, [])
  const facts = { ...noFacts, meridianOrZone: reading.meridianOrZone, mark: documentMark(reading, {}) }
  return { reading, parcel, analysis: analyse(parcel, facts), truth: load(id, 'truth.json') }
}
const ids = readdirSync(root)

test.each(ids)('%s replays through the reader interface', async (id) => {
  const r = await recordedReader(async () => load(id, 'reading.json')).read([], { signal: new AbortController().signal, onProgress: () => {} })
  expect(r).toEqual(open(id).reading)
})

describe.each(['utm-prose', 'sigef-table', 'two-pages', 'sad69-traverse'])('%s', (id) => {
  const { analysis, truth, parcel } = open(id)
  it('passes every check that can run', () => {
    expect(countLevel(analysis.findings, 'error') + countLevel(analysis.findings, 'attention'), JSON.stringify(analysis.findings.filter((f) => f.level === 'error' || f.level === 'attention'))).toBe(0)
  })
  it('lands within 5 cm of the truth', () => {
    truth.vertices.forEach((t: { label: string; lon: number; lat: number }, i: number) => {
      const p = analysis.layout.lonLat[i]!
      expect(parcel.vertices[i]!.label).toBe(t.label)
      expect(Math.hypot((p.lon - t.lon) * 111_320 * Math.cos((t.lat * Math.PI) / 180), (p.lat - t.lat) * 111_320)).toBeLessThan(0.05)
    })
  })
  it('exports KML', () => {
    const kml = toKml({ parcel, analysis, options: { title: id, includeNeighbours: false, now: new Date(0) } })!
    expect(kml.match(/<Point>/g)).toHaveLength(truth.vertices.length)
  })
})

test('utm-misread flags P-06 and offers the printed digit', () => {
  const { analysis } = open('utm-misread')
  expect(headline(analysis.findings, 'segments')).toMatchObject({ level: 'error', vertexIds: ['v6'], values: { failed: 2 } })
  expect(details(analysis.findings, 'segments')[0]!.suggestion).toEqual({ vertexId: 'v6', field: 'b', text: '7.642.331,07' })
  expect(headline(analysis.findings, 'legibility').vertexIds).toEqual(['v9'])
})

test('rumos-1978 gives a shape with no place, and says what could not be checked', () => {
  const { analysis, parcel } = open('rumos-1978')
  expect(parcel.mode).toBe('unanchored')
  expect(analysis.layout.points.every(Boolean)).toBe(true)
  expect(analysis.layout.assumedLegs).toEqual([5])
  expect(['segments', 'area', 'closure', 'reference'].map((c) => headline(analysis.findings, c as 'area').messageKey)).toEqual(['segments.none', 'area.alqueire', 'closure.assumed', 'reference.unanchored'])
})

test('the model reading of rumos-1978 gives the same corners and verdicts as the hand-written one', () => {
  const [model, written] = [open('rumos-1978', 'model-reading.json'), open('rumos-1978')]
  expect(model.reading.vertices).toHaveLength(7)
  expect(model.parcel.vertices).toHaveLength(6)
  for (const check of ['segments', 'area', 'closure'] as const) expect(headline(model.analysis.findings, check)).toEqual(headline(written.analysis.findings, check))
})

test('not-a-matricula gives nothing', () => expect(open('not-a-matricula').parcel.vertices).toEqual([]))

test('two-pages prints each corner once, the first seven on page 1', () => {
  const pages = open('two-pages').reading.vertices.map((v) => v.label?.box?.page)
  expect(pages).toEqual([1, 1, 1, 1, 1, 1, 1, 1, 2, 2, 2, 2])
})
