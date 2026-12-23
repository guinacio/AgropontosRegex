import Anthropic from '@anthropic-ai/sdk'
import { describe, expect, it, test } from 'vitest'
import { rawReadingSchema } from '../../src/core/model/schema.ts'
import type { PageImage } from '../../src/core/model/types.ts'
import { claudeReader } from '../../src/reader/claude/reader.ts'
import { mergePages, type ReadPage } from '../../src/reader/claude/merge.ts'
import type { PageItem, PagePrinted, PageReading } from '../../src/reader/claude/schema.ts'
import { httpReader } from '../../src/reader/http/client.ts'
import { ReaderError } from '../../src/reader/index.ts'
import { createApp } from '../../src/server/app.ts'

const NONE: PagePrinted = { text: '', box: [], legible: 'absent' }
const T = (text: string, box = [100, 200, 300, 220]): PagePrinted => ({ text, box, legible: 'clear' })
const V = (label: string, first?: string, second?: string): PageItem => ({ kind: 'vertex', label: label ? T(label) : NONE, first: first ? T(first) : NONE, second: second ? T(second) : NONE, order: first ? 'NE' : 'unknown', altitude: NONE })
const L = (bearing?: string, distance?: string): PageItem => ({ kind: 'leg', bearing: bearing ? T(bearing) : NONE, distance: distance ? T(distance) : NONE, neighbour: NONE, follows: 'line' })
const page = (n: number, items: PageItem[], patch: Partial<PageReading> = {}): ReadPage => ({
  page: n, width: 1000, height: 2000,
  reading: { items, datum: NONE, meridianOrZone: NONE, area: NONE, perimeter: NONE, calculationNote: NONE, returnsToStart: false, ...patch },
})
const labels = (r: ReturnType<typeof mergePages>) => r.vertices.map((v) => v.label?.text ?? null)

describe('joining pages', () => {
  it('turns pixels into page fractions', () => {
    const r = mergePages([page(3, [V('P1', '1,00', '2,00')])])
    const { page: n, x, y, w, h } = r.vertices[0]!.first!.box!
    expect([n, x, y, w, h].map((v) => Number(v.toFixed(9)))).toEqual([3, 0.1, 0.1, 0.2, 0.01])
    expect(rawReadingSchema.safeParse(r).success).toBe(true)
  })
  it('joins a vertex cut by a page break', () => {
    const r = mergePages([page(1, [V('P1', '1', '2'), L('10°', '5'), V('P2', '3')]), page(2, [{ ...V('', undefined, '4') }, L('20°', '6'), V('P3', '5', '6')])])
    expect(labels(r)).toEqual(['P1', 'P2', 'P3'])
    expect(r.vertices[1]).toMatchObject({ first: { text: '3' }, second: { text: '4' } })
    expect(r.legs[1]!.bearing!.text).toBe('20°')
  })
  it('joins a leg cut by a page break', () => {
    const r = mergePages([page(2, [L(undefined, '5'), V('P2', '3', '4')]), page(1, [V('P1', '1', '2'), L('10°')])])
    expect(labels(r)).toEqual(['P1', 'P2'])
    expect(r.legs[0]).toMatchObject({ bearing: { text: '10°' }, distance: { text: '5' } })
  })
  it('keeps legs with no named corner between them apart', () => {
    const r = mergePages([page(1, [L('77° SO', '511,50'), L('85° NO', '304'), L('10° NE', '20')])])
    expect(r.legs.map((l) => l.distance!.text)).toEqual(['511,50', '304', '20'])
    expect(r.vertices).toHaveLength(3)
  })
  it('sees the ring close, and marks a value two pages disagree on', () => {
    const r = mergePages([page(1, [V('P1', '1', '2'), L(), V('P2', '3', '412.318,42'), L(), V('P3', '5', '6'), L(), V('P1')]), page(2, [V('P2', '3', '412.378,42')])])
    expect(labels(r)).toEqual(['P1', 'P2', 'P3'])
    expect(r.returnsToStart).toBe(true)
    expect(r.vertices[1]!.second).toMatchObject({ text: '412.318,42', legible: 'doubtful' })
  })
})

describe('corners that only share a name', () => {
  it('stay apart when the name is a common word', () => {
    const r = mergePages([page(1, [V('marco'), L('10°', '5'), V('marco'), L('20°', '6'), V('marco'), L('30°', '7'), V('marco'), L('40°', '8')])])
    expect(r.legs.map((l) => l.distance!.text)).toEqual(['5', '6', '7', '8'])
  })
  it('stay apart when their coordinates are in different places', () => {
    const r = mergePages([page(1, [V('P1', '7.642.905,16', '412.318,42'), V('P2', '7.643.021,55', '412.742,87'), V('P3', '7.642.874,90', '413.106,31'), V('P2', '7.642.941,28', '413.391,76')])])
    expect(r.vertices).toHaveLength(4)
  })
})

describe('halves of a value', () => {
  it('a second coordinate returned as the first of its page goes to its place', () => {
    const r = mergePages([page(1, [V('P1', '100,00', '200,00'), V('P2', '300,00')]), page(2, [V('', '400,00')])])
    expect(r.vertices[1]).toMatchObject({ first: { text: '300,00', legible: 'clear' }, second: { text: '400,00' } })
  })
  it('a readable value wins over an unreadable one', () => {
    const r = mergePages([page(1, [], { datum: { text: '???', box: [], legible: 'unreadable' } }), page(2, [], { datum: T('SIRGAS 2000') })])
    expect(r.datum!.text).toBe('SIRGAS 2000')
  })
})

const IMAGE: PageImage = { page: 1, width: 1240, height: 1754, mediaType: 'image/jpeg', data: 'AAAA' }

/** Answers like the streaming API does, so the real SDK runs end to end without a network. */
function fakeApi(...replies: { text?: string; stop?: string; status?: number }[]) {
  const bodies: Record<string, any>[] = []
  const headers: Headers[] = []
  const fetcher = async (_: unknown, init?: RequestInit) => {
    bodies.push(JSON.parse(String(init!.body)))
    headers.push(new Headers(init!.headers))
    const { text = '', stop = 'end_turn', status = 200 } = replies[Math.min(bodies.length, replies.length) - 1]!
    if (status !== 200) return Response.json({ type: 'error', error: { type: 'x', message: 'x' } }, { status, headers: { 'x-should-retry': 'false' } })
    const events = [
      { type: 'message_start', message: { id: 'm', type: 'message', role: 'assistant', model: 'claude-opus-5-6', content: [], stop_reason: null, stop_sequence: null, usage: { input_tokens: 10, output_tokens: 1 } } },
      { type: 'content_block_start', index: 0, content_block: { type: 'text', text: '', citations: null } },
      { type: 'content_block_delta', index: 0, delta: { type: 'text_delta', text } },
      { type: 'content_block_stop', index: 0 },
      { type: 'message_delta', delta: { stop_reason: stop, stop_sequence: null }, usage: { output_tokens: 20 } },
      { type: 'message_stop' },
    ]
    return new Response(events.map((e) => `event: ${e.type}\ndata: ${JSON.stringify(e)}\n\n`).join(''), { headers: { 'content-type': 'text/event-stream' } })
  }
  const client = new Anthropic({ apiKey: 'test', fetch: fetcher as typeof fetch, maxRetries: 0 })
  return { reader: claudeReader({ client }), bodies, headers }
}
const read = (reader: ReturnType<typeof claudeReader>, pages = [IMAGE], signal = new AbortController().signal) => reader.read(pages, { signal, onProgress: () => {} })
const GOOD = JSON.stringify(page(1, [V('P1', '1', '2')]).reading)

describe('model reader, with a stand-in for the API', () => {
  it('sends one page per request with the schema, no tools, and no sampling settings', async () => {
    const api = fakeApi({ text: GOOD })
    const r = await read(api.reader, [IMAGE, { ...IMAGE, page: 2 }])
    expect(r.vertices[0]!.label!.text).toBe('P1')
    expect(api.bodies).toHaveLength(2)
    const body = api.bodies[0]!
    expect(body).toMatchObject({ model: 'claude-opus-5-6', stream: true, fallbacks: 'default', output_config: { effort: 'medium', format: { type: 'json_schema' } } })
    expect(body.tools).toBeUndefined()
    expect(body.temperature).toBeUndefined()
    expect(body.thinking).toBeUndefined()
    expect(body.messages[0].content[0]).toMatchObject({ type: 'image', transformations: { oversized_image: 'error' } })
    expect(api.headers[0]!.get('anthropic-beta')).toContain('server-side-fallback-2026-07-01')
    expect(JSON.stringify(body.output_config.format.schema)).not.toMatch(/owner|propriet|cpf|address/i)
  })
  test.each([
    [{ stop: 'refusal' }, 'refused'],
    [{ stop: 'max_tokens', text: '{"items":[' }, 'cut-off'],
    [{ stop: 'schema_enforcement_failed' }, 'schema'],
    [{ text: '{"items":[{"kind":"other"}]}' }, 'schema'],
    [{ text: 'not json' }, 'schema'],
    [{ status: 401 }, 'auth'],
    [{ status: 429 }, 'rate-limit'],
    [{ status: 413 }, 'too-large'],
    [{ status: 500 }, 'api'],
  ])('%o becomes "%s"', async (reply, code) => {
    await expect(read(fakeApi(reply).reader)).rejects.toMatchObject({ code, page: 1 })
  })
  it('tries a page again once after a schema failure', async () => {
    const api = fakeApi({ stop: 'schema_enforcement_failed' }, { text: GOOD })
    expect((await read(api.reader)).vertices).toHaveLength(1)
    expect(api.bodies).toHaveLength(2)
  })
  it('stops when asked', async () => {
    const c = new AbortController()
    c.abort()
    await expect(read(fakeApi({ text: GOOD }).reader, [IMAGE], c.signal)).rejects.toMatchObject({ code: 'aborted' })
  })
})

describe('local server', () => {
  const local = { host: '127.0.0.1:5180' }
  const post = (headers: Record<string, string>, body: unknown = { pages: [IMAGE] }) => ({ method: 'POST', headers: { ...local, 'content-type': 'application/json', ...headers }, body: JSON.stringify(body) })
  const app = createApp({ reader: fakeApi({ text: GOOD }).reader, model: 'm' })
  it('refuses other hosts, other origins and requests without its header', async () => {
    expect((await app.request('/api/status', { headers: { host: 'evil.example' } })).status).toBe(403)
    expect((await app.request('/api/status', { headers: { ...local, origin: 'https://evil.example' } })).status).toBe(403)
    expect((await app.request('/api/read', post({}))).status).toBe(403)
    expect((await app.request('/api/read', post({ 'x-agropontos': '1' }, { pages: [] }))).status).toBe(400)
  })
  it('reports whether a key exists, and nothing about it', async () => {
    expect(await (await createApp({ reader: null, model: 'm' }).request('/api/status', { headers: local })).json()).toEqual({ ready: false, model: 'm' })
  })
  const through = (a: typeof app) => httpReader(((url: string, init: RequestInit) => a.request(url, { ...init, headers: { ...(init.headers as object), ...local } })) as typeof fetch)
  it('carries a reading and its progress to the page', async () => {
    const seen: number[] = []
    const r = await through(app).read([IMAGE], { signal: new AbortController().signal, onProgress: (d) => seen.push(d) })
    expect(r.vertices).toHaveLength(1)
    expect(seen).toEqual([0, 1])
  })
  it('carries the failure code, and never the detail', async () => {
    const lines: string[] = []
    const broken = createApp({ reader: { id: 'x', read: () => Promise.reject(new Error('secret P-01')) }, model: 'm', log: (l) => lines.push(l) })
    await expect(through(broken).read([IMAGE], { signal: new AbortController().signal, onProgress: () => {} })).rejects.toBeInstanceOf(ReaderError)
    expect(lines.join()).not.toContain('secret')
    await expect(through(createApp({ reader: null, model: 'm' })).read([IMAGE], { signal: new AbortController().signal, onProgress: () => {} })).rejects.toMatchObject({ code: 'no-key' })
  })
})
