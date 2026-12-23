import { recordingSchema, type Recording } from '../../core/model/schema.ts'
import { ReaderError, type PerimeterReader } from '../index.ts'

export function parseRecording(data: unknown): Recording {
  const r = recordingSchema.safeParse(data)
  if (!r.success) throw new ReaderError('schema')
  return r.data
}

/** Replays a stored reading. The pages are ignored, so it only makes sense with the document it belongs to. */
export function recordedReader(load: () => Promise<unknown>): PerimeterReader {
  return {
    id: 'recorded',
    async read(pages, { signal, onProgress }) {
      const { reading } = parseRecording(await load())
      if (signal.aborted) throw new ReaderError('aborted')
      onProgress(pages.length, pages.length)
      return reading
    },
  }
}
