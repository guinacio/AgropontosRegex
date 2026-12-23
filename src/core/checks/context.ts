import type { Finding, Parcel, Printed } from '../model/types.ts'
import type { DecimalMark } from '../parse/decimal.ts'
import type { Layout, Measures } from '../geo/layout.ts'
import type { LegComparison } from './legs.ts'

/** Facts about the document that are not part of the parcel. */
export type DocumentFacts = {
  meridianOrZone: Printed | null
  /** Suggestions the user looked at and refused, as `suggestionKey`. */
  dismissed: string[]
  /** Text layer by page, when the PDF has one. */
  textLayer: Record<number, string>
  mark: DecimalMark
  /** True once the user set the zone by hand. */
  zoneConfirmed: boolean
}

export type CheckInput = { parcel: Parcel; layout: Layout; measures: Measures; legs: LegComparison[]; facts: DocumentFacts }
export type Check = (input: CheckInput) => Finding[]

export const suggestionKey = (s: { vertexId: string; field: string; text: string }) => `${s.vertexId}:${s.field}:${s.text}`
