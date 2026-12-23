import type { CheckId, Finding, Level, Parcel } from '../model/types.ts'
import { layout, measures, type Layout, type Measures } from '../geo/layout.ts'
import { area } from './area.ts'
import { closure } from './closure.ts'
import type { Check, DocumentFacts } from './context.ts'
import { crossing } from './crossing.ts'
import { compareLegs, type LegComparison } from './legs.ts'
import { legibility } from './legibility.ts'
import { perimeter } from './perimeter.ts'
import { reference } from './reference.ts'
import { segments } from './segments.ts'
import { shape } from './shape.ts'

export type Analysis = { layout: Layout; measures: Measures; legs: LegComparison[]; findings: Finding[] }

const CHECKS: Record<CheckId, Check> = { segments, area, perimeter, closure, reference, shape, crossing, legibility }
export const CHECK_ORDER = Object.keys(CHECKS) as CheckId[]

export const noFacts: DocumentFacts = { meridianOrZone: null, dismissed: [], textLayer: {}, mark: 'comma', zoneConfirmed: false }

export function analyse(parcel: Parcel, facts: DocumentFacts = noFacts): Analysis {
  const l = layout(parcel)
  const input = { parcel, layout: l, measures: measures(parcel, l), legs: compareLegs(parcel), facts }
  return { layout: l, measures: input.measures, legs: input.legs, findings: CHECK_ORDER.flatMap((id) => CHECKS[id](input)) }
}

export const headline = (findings: Finding[], id: CheckId) => findings.find((f) => f.check === id)!
export const details = (findings: Finding[], id: CheckId) => findings.filter((f) => f.check === id).slice(1)

export const countLevel = (findings: Finding[], level: Level) => CHECK_ORDER.filter((id) => headline(findings, id).level === level).length
