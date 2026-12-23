import type { RawReading } from '../../core/model/types.ts'
import { ReaderError, type PerimeterReader } from '../index.ts'
import { CLIENT_HEADER, readEventSchema, statusSchema, type Status } from './protocol.ts'

export async function fetchStatus(fetcher: typeof fetch = fetch): Promise<Status | null> {
  try {
    const r = await fetcher('/api/status')
    return r.ok ? statusSchema.parse(await r.json()) : null
  } catch {
    return null
  }
}

/** Sends pages to the local server, which holds the key. */
export function httpReader(fetcher: typeof fetch = fetch): PerimeterReader {
  return {
    id: 'http',
    async read(pages, { signal, onProgress }): Promise<RawReading> {
      const failed = () => new ReaderError(signal.aborted ? 'aborted' : 'network')
      let response: Response
      try {
        response = await fetcher('/api/read', { method: 'POST', signal, headers: { 'content-type': 'application/json', [CLIENT_HEADER]: '1' }, body: JSON.stringify({ pages }) })
      } catch {
        throw failed()
      }
      if (response.status === 413) throw new ReaderError('too-large')
      if (!response.ok || !response.body) throw new ReaderError('api')
      const reader = response.body.pipeThrough(new TextDecoderStream()).getReader()
      let buffer = ''
      for (;;) {
        const { done, value } = await reader.read().catch(() => {
          throw failed()
        })
        if (done) throw failed()
        buffer += value
        const lines = buffer.split('\n')
        buffer = lines.pop()!
        for (const line of lines) {
          if (!line.trim()) continue
          const event = readEventSchema.safeParse(JSON.parse(line))
          if (!event.success) throw new ReaderError('schema')
          if (event.data.type === 'result') return event.data.reading
          if (event.data.type === 'error') throw new ReaderError(event.data.code, event.data.page)
          onProgress(event.data.done, event.data.total)
        }
      }
    },
  }
}
