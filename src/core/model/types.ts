/**
 * Shared contracts, frozen at the start of v2 (plan, section 5).
 *
 * Differences from the plan, made before freezing:
 *  - `Value.value` may be null, so a number that could not be read keeps its printed text.
 *  - `Parcel.returnsToStart` carries what the document says about closing the perimeter.
 *  - `CheckId` and `NumberField` name the strings the plan left open.
 */

/** Position on a page, each number from 0 to 1. */
export type Box = { page: number; x: number; y: number; w: number; h: number }

export type Legibility = 'clear' | 'doubtful' | 'unreadable'

/** Text exactly as printed. Never interpreted, never corrected. */
export type Printed = { text: string; box: Box | null; legible: Legibility }

export type CoordinateOrder = 'NE' | 'EN' | 'LATLON' | 'LONLAT'
export type Follows = 'line' | 'watercourse' | 'road' | 'unknown'

export type RawVertex = {
  label: Printed | null
  /** Coordinates in the order they are printed. */
  first: Printed | null
  second: Printed | null
  order: CoordinateOrder | null
  altitude: Printed | null
}

/** `legs[i]` leaves `vertices[i]`. */
export type RawLeg = {
  bearing: Printed | null
  distance: Printed | null
  neighbour: Printed | null
  follows: Follows
}

/** What a reader returns. */
export type RawReading = {
  vertices: RawVertex[]
  legs: RawLeg[]
  datum: Printed | null
  meridianOrZone: Printed | null
  area: Printed | null
  perimeter: Printed | null
  calculationNote: Printed | null
  returnsToStart: boolean
}

export type Datum = 'SIRGAS2000' | 'WGS84' | 'SAD69' | 'UNSUPPORTED' | 'UNKNOWN'
export type Hemisphere = 'N' | 'S'
export type Crs = { datum: Datum; kind: 'utm' | 'geographic'; zone?: number; hemisphere?: Hemisphere }

/** `step` is the printed resolution: 0.01 for "412.318,42", 1/60 for "113°23'". */
export type Value = { value: number | null; step: number; source: Printed | null; edited: boolean }

/** `a` is E or longitude, `b` is N or latitude, whatever order the document prints. */
export type Vertex = { id: string; label: string; a: Value | null; b: Value | null; altitude: Value | null }

/** Bearings are azimuths in degrees clockwise from north, even when printed as "rumos". */
export type Leg = {
  from: string
  to: string
  bearing: Value | null
  distance: Value | null
  neighbour: string | null
  follows: Follows
}

export type ParcelMode = 'coordinates' | 'anchored' | 'unanchored'
export type BearingKind = 'plane' | 'geodetic' | 'magnetic' | 'unknown'
export type AreaMethod = 'local' | 'utm' | 'unknown'

/** What the app works with. `legs[i]` goes from `vertices[i]` to the next one, and the last goes to the first. */
export type Parcel = {
  crs: Crs
  mode: ParcelMode
  bearingKind: BearingKind
  areaMethod: AreaMethod
  vertices: Vertex[]
  legs: Leg[]
  statedAreaHa: Value | null
  statedPerimeterM: Value | null
  returnsToStart: boolean
}

export type CheckId =
  | 'segments'
  | 'area'
  | 'perimeter'
  | 'closure'
  | 'reference'
  | 'shape'
  | 'crossing'
  | 'legibility'

export type Level = 'ok' | 'attention' | 'error' | 'not-applicable'
export type NumberField = 'a' | 'b'

/** Each check returns its headline first, then the details. Checks never change data. */
export type Finding = {
  check: CheckId
  level: Level
  vertexIds: string[]
  messageKey: string
  values: Record<string, number | string>
  suggestion?: Suggestion
}

export type Suggestion = { vertexId: string; field: NumberField; text: string }

/** A page as it leaves the browser: already rotated, already blacked out. `data` is base64. */
export type PageImage = {
  page: number
  width: number
  height: number
  mediaType: 'image/png' | 'image/jpeg'
  data: string
}

export type ReadOptions = {
  signal: AbortSignal
  onProgress(done: number, total: number): void
}

export interface PerimeterReader {
  readonly id: string
  read(pages: PageImage[], options: ReadOptions): Promise<RawReading>
}
