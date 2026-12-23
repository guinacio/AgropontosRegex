import { readdirSync, readFileSync } from 'node:fs'
import { describe, expect, it, test } from 'vitest'
import { en } from '../../src/app/i18n/en.ts'
import { pt } from '../../src/app/i18n/pt-BR.ts'
import { lengthInside, placeLabel, textBox } from '../../src/app/map/labels.ts'
import { fitView, niceStep, project, zoomAt } from '../../src/app/map/view.ts'
import { turnMask } from '../../src/app/document/prepare-page.ts'
import { READER_ERRORS } from '../../src/reader/index.ts'
import { pageSize } from '../../src/reader/image-size.ts'
import { score } from '../../scripts/score.ts'
import { documentOf, P, PLOT } from './build.ts'

test('every message a check can send has words in both languages', () => {
  const folder = new URL('../../src/core/checks/', import.meta.url)
  const source = readdirSync(folder).map((f) => readFileSync(new URL(f, folder), 'utf8')).join('\n')
  const keys = [...source.matchAll(/'((?:segments|area|perimeter|closure|reference|shape|crossing|legibility)\.\w+)'/g)].map((m) => m[1]!)
  keys.push(...['minutes', 'seconds', 'azimuth', 'rumo', 'latitude', 'longitude', 'unreadable'].map((k) => `shape.${k}`))
  expect(new Set(keys).size).toBeGreaterThan(40)
  for (const k of keys) {
    expect(pt.findings, k).toHaveProperty([k])
    expect(en.findings, k).toHaveProperty([k])
  }
  for (const c of READER_ERRORS) expect(pt.errors[c] && en.errors[c], c).toBeTruthy()
})

describe('image size', () => {
  it('stays inside the limits, so no page is resized on the way', () => {
    for (const aspect of [841.89 / 595.28, 595.28 / 841.89, 1, 3, 0.2]) {
      const { width, height } = pageSize(aspect)
      expect(Math.ceil(width / 28) * Math.ceil(height / 28)).toBeLessThanOrEqual(4784)
      expect(Math.max(width, height)).toBeLessThanOrEqual(2576)
      expect(height / width).toBeCloseTo(aspect, 1)
    }
    expect(pageSize(841.89 / 595.28).width).toBeGreaterThan(1500)
  })
})

test('four quarter turns bring a cover back', () => {
  const m = { x: 0.1, y: 0.2, w: 0.3, h: 0.05 }
  const back = turnMask(turnMask(turnMask(turnMask(m))))
  for (const k of ['x', 'y', 'w', 'h'] as const) expect(back[k]).toBeCloseTo(m[k], 9)
})

test('zooming keeps the point under the cursor', () => {
  const size = { width: 600, height: 400 }
  const view = fitView([{ x: 0, y: 0 }, { x: 1000, y: 500 }], size)
  const at = { x: 123, y: 77 }
  const metre = { x: view.cx + (at.x - 300) / view.k, y: view.cy - (at.y - 200) / view.k }
  const p = project(zoomAt(view, size, 2.5, at), size)(metre)
  expect(p.x).toBeCloseTo(at.x, 6)
  expect(p.y).toBeCloseTo(at.y, 6)
  expect([niceStep(3), niceStep(90), niceStep(130)]).toEqual([5, 100, 200])
})

test('the scorer counts exact matches only', () => {
  const got = documentOf(PLOT)
  got.vertices[5]!.first = P('7.642.381,07')
  const first = score(documentOf(PLOT), got).find((s) => s.field === 'first')!
  expect(first).toMatchObject({ right: 11, total: 12 })
  expect(first.wrong[0]).toContain('vertex 6')
})

describe('map labels', () => {
  const size = { width: 600, height: 400 }
  it('takes the first free place', () => {
    const places = [{ x: 300, y: 200 }, { x: 300, y: 240 }, { x: 300, y: 280 }]
    expect(placeLabel(places, 100, [], [], size)).toEqual(places[0])
    expect(placeLabel(places, 100, [textBox(places[0]!, 40)], [], size)).toEqual(places[1])
    expect(placeLabel(places, 100, [textBox(places[0]!, 40)], [[{ x: 0, y: 236 }, { x: 600, y: 236 }]], size)).toEqual(places[2])
  })
  it('stays on the drawing, and settles for the least bad place', () => {
    expect(placeLabel([{ x: -50, y: 900 }], 100, [], [], size)).toEqual({ x: 58, y: 390 })
    const wall = { x: 0, y: 0, w: 600, h: 230 }
    expect(placeLabel([{ x: 300, y: 100 }, { x: 300, y: 235 }], 100, [wall], [], size)).toEqual({ x: 300, y: 235 })
  })
  it('measures a line through a box', () => {
    const box = { x: 10, y: 10, w: 20, h: 20 }
    expect(lengthInside([{ x: 0, y: 20 }, { x: 100, y: 20 }], box)).toBeCloseTo(20)
    expect(lengthInside([{ x: 0, y: 40 }, { x: 100, y: 40 }], box)).toBe(0)
    expect(lengthInside([{ x: 20, y: 0 }, { x: 20, y: 5 }], box)).toBe(0)
  })
})
