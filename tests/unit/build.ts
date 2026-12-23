import type { CoordinateOrder, Parcel, Printed, RawLeg, RawReading, RawVertex } from '../../src/core/model/types.ts'
import { interpret, type InterpretOptions } from '../../src/core/parse/interpret.ts'
import { formatAzimuth } from '../../src/core/parse/angle.ts'
import { formatNumber } from '../../src/core/model/format.ts'
import { azimuth, distance, type XY } from '../../src/core/geo/plane.ts'

export const P = (text: string, legible: Printed['legible'] = 'clear'): Printed => ({ text, box: null, legible })
export const vertex = (label: string | null, first?: string, second?: string, order: CoordinateOrder | null = 'NE', altitude?: string): RawVertex => ({
  label: label === null ? null : P(label),
  first: first === undefined ? null : P(first),
  second: second === undefined ? null : P(second),
  order: first === undefined ? null : order,
  altitude: altitude === undefined ? null : P(altitude),
})
export const leg = (bearing?: string, distance?: string, extra: Partial<RawLeg> = {}): RawLeg => ({
  bearing: bearing === undefined ? null : P(bearing),
  distance: distance === undefined ? null : P(distance),
  neighbour: null,
  follows: 'line',
  ...extra,
})
export const reading = (patch: Partial<RawReading>): RawReading => ({
  vertices: [],
  legs: [],
  datum: P('SIRGAS 2000'),
  meridianOrZone: P('fuso 23S'),
  area: null,
  perimeter: null,
  calculationNote: P('calculados no plano de projeção UTM'),
  returnsToStart: true,
  ...patch,
})
export const parcelOf = (raw: RawReading, options: InterpretOptions = {}): Parcel => interpret(raw, options)

/** The plot of the mockups. */
export const PLOT: [number, number][] = [
  [412318.42, 7642905.16], [412742.87, 7643021.55], [413106.31, 7642874.9], [413391.76, 7642941.28],
  [413587.05, 7642603.72], [413498.63, 7642331.07], [413642.18, 7642018.44], [413275.9, 7641786.23],
  [412894.37, 7641862.71], [412611.08, 7641695.48], [412240.55, 7641933.86], [412127.93, 7642417.39],
]

/** A document written from known corners, the way a surveyor would print it. */
export function documentOf(plot: [number, number][], patch: Partial<RawReading> = {}): RawReading {
  const pts: XY[] = plot.map(([x, y]) => ({ x, y }))
  const next = (i: number) => pts[(i + 1) % pts.length]!
  return reading({
    vertices: pts.map((p, i) => vertex(`P-${String(i + 1).padStart(2, '0')}`, formatNumber(p.y, 2), formatNumber(p.x, 2))),
    legs: pts.map((p, i) => leg(formatAzimuth(azimuth(p, next(i))), formatNumber(distance(p, next(i)), 2))),
    ...patch,
  })
}
