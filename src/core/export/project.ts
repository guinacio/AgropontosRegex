import { z } from 'zod'
import { editSchema, type Edit } from '../edit/edits.ts'
import { rawReadingSchema } from '../model/schema.ts'
import type { RawReading } from '../model/types.ts'

export const PROJECT_VERSION = 1

const projectSchema = z.object({
  format: z.literal('agropontos'),
  version: z.literal(PROJECT_VERSION),
  title: z.string().max(300),
  reading: rawReadingSchema,
  edits: z.array(editSchema).max(20_000),
})
export type Project = { title: string; reading: RawReading; edits: Edit[] }

/** The reading and the list of edits. Page images are never stored. */
export const saveProject = ({ title, reading, edits }: Project): string =>
  JSON.stringify({ format: 'agropontos', version: PROJECT_VERSION, title, reading, edits }, null, 1) + '\n'

export type OpenResult = { ok: true; project: Project } | { ok: false; reason: 'not-json' | 'not-a-project' | 'newer-version' }

export function openProject(text: string): OpenResult {
  let data: unknown
  try {
    data = JSON.parse(text)
  } catch {
    return { ok: false, reason: 'not-json' }
  }
  const head = z.object({ format: z.literal('agropontos'), version: z.number() }).safeParse(data)
  if (!head.success) return { ok: false, reason: 'not-a-project' }
  if (head.data.version > PROJECT_VERSION) return { ok: false, reason: 'newer-version' }
  const parsed = projectSchema.safeParse(data)
  if (!parsed.success) return { ok: false, reason: 'not-a-project' }
  const { title, reading, edits } = parsed.data
  return { ok: true, project: { title, reading, edits } }
}
