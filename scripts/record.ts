/**
 * Reads every fictitious document with the live model and stores the answers.
 * Needs a key and costs money. Never run by the tests.
 *   npm run record            all documents
 *   npm run record rumos-1978 one document
 */
import { readdir, readFile, writeFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import Anthropic from '@anthropic-ai/sdk'
import { recordingSchema, type Recording } from '../src/core/model/schema.ts'
import type { PageImage } from '../src/core/model/types.ts'
import { PROMPT_VERSION } from '../src/reader/claude/prompt.ts'
import { claudeReader, DEFAULT_MODEL } from '../src/reader/claude/reader.ts'
import { pageSize } from '../src/reader/image-size.ts'
import { openPdfBrowser } from './pdf-browser.ts'
import { score } from './score.ts'

if (!process.env.ANTHROPIC_API_KEY && !process.env.ANTHROPIC_AUTH_TOKEN && !process.env.ANTHROPIC_PROFILE) {
  console.error('No credential found. Set ANTHROPIC_API_KEY in .env.')
  process.exit(1)
}

/** Runs in the browser. */
async function pagesOf(size: { width: number; height: number }): Promise<string[]> {
  // oxlint-disable-next-line typescript/ban-ts-comment
  // @ts-ignore served by pdf-browser
  const pdfjs = await import('/build/pdf.min.mjs')
  pdfjs.GlobalWorkerOptions.workerSrc = '/build/pdf.worker.min.mjs'
  const doc = await pdfjs.getDocument({ url: '/document.pdf', standardFontDataUrl: '/standard_fonts/', wasmUrl: '/wasm/' }).promise
  const out: string[] = []
  for (let n = 1; n <= doc.numPages; n++) {
    const page = await doc.getPage(n)
    const canvas = Object.assign(document.createElement('canvas'), size)
    await page.render({ canvas, viewport: page.getViewport({ scale: size.width / page.getViewport({ scale: 1 }).width }) }).promise
    out.push(canvas.toDataURL('image/jpeg', 0.9).split(',')[1]!)
  }
  return out
}

const root = fileURLToPath(new URL('../fixtures/', import.meta.url))
const model = process.env.AGROPONTOS_MODEL || DEFAULT_MODEL
const wanted = process.argv.slice(2)
const load = async (id: string) => recordingSchema.parse(JSON.parse(await readFile(`${root}${id}/reading.json`, 'utf8'))).reading
const usage = { input: 0, output: 0, pages: 0 }
const reader = claudeReader({
  client: new Anthropic(),
  model,
  onUsage: (u) => {
    usage.input += u.inputTokens
    usage.output += u.outputTokens
    usage.pages++
  },
})

const browser = await openPdfBrowser()
try {
  for (const id of await readdir(root)) {
    if (wanted.length && !wanted.includes(id)) continue
    const size = pageSize(841.89 / 595.28)
    const images = await browser.run(new Uint8Array(await readFile(`${root}${id}/document.pdf`)), pagesOf, size)
    const pages = images.map((data, i): PageImage => ({ page: i + 1, ...size, mediaType: 'image/jpeg', data }))
    const reading = await reader.read(pages, { signal: new AbortController().signal, onProgress: () => {} })
    const recording: Recording = { provenance: { kind: 'model', date: new Date().toISOString().slice(0, 10), model, promptVersion: PROMPT_VERSION }, reading }
    await writeFile(`${root}${id}/model-reading.json`, JSON.stringify(recording, null, 1) + '\n')
    // The misread sample has a wrong digit on purpose, so it is compared with what the page prints.
    const expected = await load(id === 'utm-misread' ? 'utm-prose' : id)
    console.log(`\n${id}`)
    for (const s of score(expected, reading)) console.log(`  ${s.field.padEnd(10)} ${s.right}/${s.total}${s.wrong.length ? `  ${s.wrong.slice(0, 3).join('; ')}` : ''}`)
  }
  console.log(`\n${usage.pages} pages, ${usage.input} input tokens, ${usage.output} output tokens`)
} finally {
  await browser.close()
}
