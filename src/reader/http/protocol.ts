import { z } from 'zod'
import { pageImageSchema, rawReadingSchema } from '../../core/model/schema.ts'
import { READER_ERRORS } from '../index.ts'

export const MAX_PAGES = 30
export const CLIENT_HEADER = 'x-agropontos'

export const readRequestSchema = z.object({ pages: z.array(pageImageSchema).min(1).max(MAX_PAGES) })

/** One JSON object per line. */
export const readEventSchema = z.discriminatedUnion('type', [
  z.object({ type: z.literal('progress'), done: z.number(), total: z.number() }),
  z.object({ type: z.literal('result'), reading: rawReadingSchema }),
  z.object({ type: z.literal('error'), code: z.enum(READER_ERRORS), page: z.number().optional() }),
])
export type ReadEvent = z.infer<typeof readEventSchema>

export const statusSchema = z.object({ ready: z.boolean(), model: z.string() })
export type Status = z.infer<typeof statusSchema>
