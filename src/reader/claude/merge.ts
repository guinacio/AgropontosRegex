import type { Box, CoordinateOrder, Printed, RawLeg, RawReading, RawVertex } from '../../core/model/types.ts'
import type { PagePrinted, PageReading } from './schema.ts'

export type ReadPage = { page: number; width: number; height: number; reading: PageReading }

function toBox(b: number[], { page, width, height }: ReadPage): Box | null {
  if (b.length !== 4) return null
  const clamp = (v: number) => Math.min(1, Math.max(0, v))
  const [x1, y1, x2, y2] = [clamp(b[0]! / width), clamp(b[1]! / height), clamp(b[2]! / width), clamp(b[3]! / height)]
  return x2 > x1 && y2 > y1 ? { page, x: x1, y: y1, w: x2 - x1, h: y2 - y1 } : null
}

function toPrinted(p: PagePrinted, page: ReadPage): Printed | null {
  if (p.legible === 'absent' || (p.text.trim() === '' && p.legible !== 'unreadable')) return null
  return { text: p.text.trim().slice(0, 400), box: toBox(p.box, page), legible: p.legible }
}

const same = (a: string, b: string) => a.replace(/\s+/g, '').toLowerCase() === b.replace(/\s+/g, '').toLowerCase()

/** The same print read twice may differ in a character or two. More than that is another number. */
function near(a: Printed | null, b: Printed | null): boolean {
  if (!a || !b || same(a.text, b.text)) return true
  if (a.legible === 'unreadable' || b.legible === 'unreadable') return true
  return a.text.length > 4 && a.text.length === b.text.length && [...a.text].filter((c, i) => c !== b.text[i]).length <= 2
}

/** Keeps the first text that can be read. Two pages that print different values make it doubtful. */
function join(a: Printed | null, b: Printed | null): Printed | null {
  if (!a || !b) return a ?? b
  if (a.legible === 'unreadable' || b.legible === 'unreadable') return a.legible === 'unreadable' ? b : a
  return same(a.text, b.text) ? a : { ...a, legible: 'doubtful' }
}

function joinVertex(a: RawVertex, b: RawVertex, split = false): RawVertex {
  // Cut between its two coordinates, the second one may come back as the first of its page.
  const late = split && a.first && !a.second && b.first && !b.second && !same(a.first.text, b.first.text)
  const c = late ? { ...b, first: null, second: b.first } : b
  return {
    label: a.label ?? c.label,
    first: join(a.first, c.first),
    second: join(a.second, c.second),
    order: a.order ?? c.order,
    altitude: join(a.altitude, c.altitude),
  }
}
const joinLeg = (a: RawLeg, b: RawLeg): RawLeg => ({
  bearing: join(a.bearing, b.bearing),
  distance: join(a.distance, b.distance),
  neighbour: a.neighbour ?? b.neighbour,
  follows: a.follows === 'unknown' ? b.follows : a.follows,
})
const blankLeg: RawLeg = { bearing: null, distance: null, neighbour: null, follows: 'unknown' }

/** Two halves of one thing cut by a page break share no field. */
const halves = (a: RawLeg, b: RawLeg) => !(a.bearing && b.bearing) && !(a.distance && b.distance)
const sameLabel = (a: RawVertex, b: RawVertex) => !!a.label && !!b.label && same(a.label.text, b.label.text)

/** "marco" can be any corner and "P-?" can be several, so such names never join two corners by themselves. */
function sameCorner(a: RawVertex, b: RawVertex): boolean {
  if (!sameLabel(a, b) || !near(a.first, b.first) || !near(a.second, b.second)) return false
  const name = a.label!.text
  return (/\d/.test(name) && !name.includes('?')) || (!!a.first && !!b.first && !!a.second && !!b.second)
}

export function mergePages(pages: ReadPage[]): RawReading {
  const vertices: RawVertex[] = []
  const legs: RawLeg[] = []
  let at = -1
  let previous: { kind: 'vertex' | 'leg'; page: number } | null = null
  let returnsToStart = false

  const addVertex = (v: RawVertex) => {
    vertices.push(v)
    legs.push(blankLeg)
    at = vertices.length - 1
  }

  for (const page of pages.toSorted((p, q) => p.page - q.page)) {
    returnsToStart ||= page.reading.returnsToStart
    for (const item of page.reading.items) {
      const p = (x: PagePrinted) => toPrinted(x, page)
      const broken = previous !== null && previous.page !== page.page
      if (item.kind === 'vertex') {
        const order: CoordinateOrder | null = item.order === 'unknown' ? null : item.order
        const v: RawVertex = { label: p(item.label), first: p(item.first), second: p(item.second), order, altitude: p(item.altitude) }
        const current = vertices[at]
        const known = vertices.findIndex((x) => sameCorner(x, v))
        if (broken && previous!.kind === 'vertex' && current && (!v.label || sameLabel(current, v))) vertices[at] = joinVertex(current, v, true)
        else if (known >= 0) {
          vertices[known] = joinVertex(vertices[known]!, v)
          // Naming the first corner again after others closes the ring.
          if (known === 0 && vertices.length > 2) returnsToStart = true
          at = known
        } else addVertex(v)
      } else {
        const l: RawLeg = { bearing: p(item.bearing), distance: p(item.distance), neighbour: p(item.neighbour), follows: item.follows }
        const continues = broken && previous!.kind === 'leg' && legs[at] && halves(legs[at]!, l)
        if (previous?.kind === 'leg' && !continues) addVertex({ label: null, first: null, second: null, order: null, altitude: null })
        if (at < 0) addVertex({ label: null, first: null, second: null, order: null, altitude: null })
        legs[at] = joinLeg(legs[at]!, l)
      }
      previous = { kind: item.kind, page: page.page }
    }
  }

  const header = (key: 'datum' | 'meridianOrZone' | 'area' | 'perimeter' | 'calculationNote') =>
    pages.toSorted((p, q) => p.page - q.page).reduce<Printed | null>((found, page) => join(found, toPrinted(page.reading[key], page)), null)

  return {
    vertices,
    legs,
    datum: header('datum'),
    meridianOrZone: header('meridianOrZone'),
    area: header('area'),
    perimeter: header('perimeter'),
    calculationNote: header('calculationNote'),
    returnsToStart,
  }
}
