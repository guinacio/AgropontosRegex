import { z } from 'zod'

/**
 * What the model fills in for one page. No unions with null: an absent text is an empty
 * string marked "absent", which keeps the output grammar small.
 * There is no field for owners, CPF or addresses.
 */
const printed = z.object({
  text: z.string().describe('Exactly the printed characters, or "" when absent'),
  box: z.array(z.number().int()).describe('[left, top, right, bottom] in pixels of this image, or [] when absent'),
  legible: z.enum(['clear', 'doubtful', 'unreadable', 'absent']),
})

const vertex = z.object({
  kind: z.literal('vertex'),
  label: printed,
  first: printed.describe('The coordinate printed first'),
  second: printed.describe('The coordinate printed second'),
  order: z.enum(['NE', 'EN', 'LATLON', 'LONLAT', 'unknown']),
  altitude: printed,
})

const leg = z.object({
  kind: z.literal('leg'),
  bearing: printed.describe('Azimute or rumo, with its quadrant letters'),
  distance: printed,
  neighbour: printed.describe('Confrontante, as printed'),
  follows: z.enum(['line', 'watercourse', 'road', 'unknown']),
})

export const pageReadingSchema = z.object({
  items: z.array(z.union([vertex, leg])).describe('Vertices and legs in reading order'),
  datum: printed,
  meridianOrZone: printed,
  area: printed,
  perimeter: printed,
  calculationNote: printed.describe('The sentence that says how azimuths, distances and area were calculated'),
  returnsToStart: z.boolean().describe('True when this page says the perimeter returns to its first vertex'),
})
export type PageReading = z.infer<typeof pageReadingSchema>
export type PagePrinted = z.infer<typeof printed>
export type PageItem = PageReading['items'][number]
