import { Hono } from 'hono'
import { bodyLimit } from 'hono/body-limit'
import { stream } from 'hono/streaming'
import type { PerimeterReader } from '../core/model/types.ts'
import { ReaderError } from '../reader/index.ts'
import { CLIENT_HEADER, readRequestSchema, type ReadEvent, type Status } from '../reader/http/protocol.ts'

export type ServerConfig = {
  /** Null when there is no key. */
  reader: PerimeterReader | null
  model: string
  log?(line: string): void
}

const LOCAL = new Set(['127.0.0.1', 'localhost', '[::1]'])
const hostname = (url: string) => {
  try {
    return new URL(url).hostname
  } catch {
    return ''
  }
}

export function createApp({ reader, model, log = () => {} }: ServerConfig) {
  const app = new Hono()

  // Only this machine, and only this page. The Host check stops a site that points its own name at
  // 127.0.0.1. The custom header forces a preflight, which is never answered, on any other origin.
  app.use('*', async (c, next) => {
    if (!LOCAL.has(hostname(`http://${c.req.header('host') ?? ''}`))) return c.text('forbidden', 403)
    const origin = c.req.header('origin')
    if (origin && !LOCAL.has(hostname(origin))) return c.text('forbidden', 403)
    await next()
    c.header('X-Frame-Options', 'DENY')
    c.header('X-Content-Type-Options', 'nosniff')
    c.header('Referrer-Policy', 'no-referrer')
  })

  app.get('/api/status', (c) => c.json({ ready: reader !== null, model } satisfies Status))

  app.post('/api/read', bodyLimit({ maxSize: 120 * 1024 * 1024, onError: (c) => c.text('too large', 413) }), async (c) => {
    if (c.req.header(CLIENT_HEADER) !== '1' || !c.req.header('content-type')?.startsWith('application/json')) return c.text('forbidden', 403)
    const body = readRequestSchema.safeParse(await c.req.json().catch(() => null))
    if (!body.success) return c.text('bad request', 400)
    c.header('content-type', 'application/x-ndjson')
    c.header('cache-control', 'no-store')
    return stream(c, async (out) => {
      const abort = new AbortController()
      out.onAbort(() => abort.abort())
      const send = (event: ReadEvent) => out.write(JSON.stringify(event) + '\n')
      const started = Date.now()
      const { pages } = body.data
      try {
        if (!reader) throw new ReaderError('no-key')
        const reading = await reader.read(pages, { signal: abort.signal, onProgress: (done, total) => void send({ type: 'progress', done, total }) })
        await send({ type: 'result', reading })
        log(`read pages=${pages.length} vertices=${reading.vertices.length} ms=${Date.now() - started}`)
      } catch (e) {
        const { code, page } = e instanceof ReaderError ? e : new ReaderError('api')
        log(`read failed code=${code} pages=${pages.length} ms=${Date.now() - started}`)
        await send({ type: 'error', code, ...(page !== undefined && { page }) })
      }
    })
  })
  app.all('/api/*', (c) => c.text('not found', 404))
  return app
}
