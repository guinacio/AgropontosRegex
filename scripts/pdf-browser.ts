import { createServer } from 'node:http'
import { readFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { chromium } from '@playwright/test'

const PDFJS = fileURLToPath(new URL('../node_modules/pdfjs-dist/', import.meta.url))

/** A headless browser with pdf.js at /build and the current file at /document.pdf. Node alone cannot draw a PDF. */
export async function openPdfBrowser() {
  let current: Uint8Array = new Uint8Array()
  const server = createServer(async (req, res) => {
    const path = new URL(req.url!, 'http://x').pathname
    if (path === '/') return res.setHeader('content-type', 'text/html').end('<!doctype html>')
    if (path === '/document.pdf') return res.end(current)
    if (path.includes('..') || !/^\/(build|standard_fonts|wasm)\//.test(path)) return res.writeHead(404).end()
    if (path.endsWith('.mjs')) res.setHeader('content-type', 'text/javascript')
    res.end(await readFile(PDFJS + path.slice(1)).catch(() => ''))
  })
  await new Promise<void>((ok) => server.listen(0, '127.0.0.1', ok))
  const { port } = server.address() as { port: number }
  const browser = await chromium.launch({ ...(process.env.BROWSER_PATH && { executablePath: process.env.BROWSER_PATH }) })
  return {
    async run<A, R>(pdf: Uint8Array, task: (args: A) => Promise<R>, args: A): Promise<R> {
      current = pdf
      const page = await browser.newPage()
      try {
        await page.goto(`http://127.0.0.1:${port}/`)
        return (await page.evaluate(task as (a: unknown) => Promise<R>, args)) as R
      } finally {
        await page.close()
      }
    },
    async close() {
      await browser.close()
      server.close()
    },
  }
}
