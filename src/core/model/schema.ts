import { z } from 'zod'
import type { RawReading } from './types.ts'

/** Longest text and longest list a document may hold. Anything that builds a reading keeps to these. */
export const MAX_TEXT = 400
export const MAX_VERTICES = 5000
const text = z.string().max(MAX_TEXT)

export const boxSchema = z.object({
  page: z.number().int().min(1),
  x: z.number().min(0).max(1),
  y: z.number().min(0).max(1),
  w: z.number().min(0).max(1),
  h: z.number().min(0).max(1),
})

export const printedSchema = z.object({
  text,
  box: boxSchema.nullable(),
  legible: z.enum(['clear', 'doubtful', 'unreadable']),
})

const printed = printedSchema.nullable()

export const rawReadingSchema: z.ZodType<RawReading> = z.object({
  vertices: z
    .array(
      z.object({
        label: printed,
        first: printed,
        second: printed,
        order: z.enum(['NE', 'EN', 'LATLON', 'LONLAT']).nullable(),
        altitude: printed,
      }),
    )
    .max(MAX_VERTICES),
  legs: z
    .array(
      z.object({
        bearing: printed,
        distance: printed,
        neighbour: printed,
        follows: z.enum(['line', 'watercourse', 'road', 'unknown']),
      }),
    )
    .max(MAX_VERTICES),
  datum: printed,
  meridianOrZone: printed,
  area: printed,
  perimeter: printed,
  calculationNote: printed,
  returnsToStart: z.boolean(),
})

/** Where a stored reading came from. A hand-written one is never presented as model output. */
export const recordingSchema = z.object({
  provenance: z.discriminatedUnion('kind', [
    z.object({ kind: z.literal('hand-written'), date: z.string(), note: z.string() }),
    z.object({ kind: z.literal('model'), date: z.string(), model: z.string(), promptVersion: z.string() }),
  ]),
  reading: rawReadingSchema,
})
export type Recording = z.infer<typeof recordingSchema>

export const pageImageSchema = z.object({
  page: z.number().int().min(1).max(500),
  width: z.number().int().min(1).max(4000),
  height: z.number().int().min(1).max(4000),
  mediaType: z.enum(['image/png', 'image/jpeg']),
  data: z.base64().max(12_000_000),
})
