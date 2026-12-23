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

/** Keeps the first text. Two pages that print different values make it doubtful. */
function join(a: Printed | null, b: Printed | null): Printed | null {
  if (!a || !b) return a ?? b
  return same(a.text, b.text) ? a : { ...a, legible: 'doubtful' }
}

const joinVertex = (a: RawVertex, b: RawVertex): RawVertex => ({
  label: a.label ?? b.label,
  first: join(a.first, b.first),
  second: join(a.second, b.second),
  order: a.order ?? b.order,
  altitude: join(a.altitude, b.altitude),
})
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
        const known = vertices.findIndex((x) => sameLabel(x, v))
        if (broken && previous!.kind === 'vertex' && current && (!v.label || sameLabel(current, v))) vertices[at] = joinVertex(current, v)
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
