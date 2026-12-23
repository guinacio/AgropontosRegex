import { createServer } from 'node:http'
import { readFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { chromium } from '@playwright/test'
import { PDFDocument } from 'pdf-lib'
import type { Box, RawReading } from '../../src/core/model/types.ts'
import type { Fixture } from './documents.ts'

const PDFJS = fileURLToPath(new URL('../../node_modules/pdfjs-dist/', import.meta.url))
const WIDTH = 1240

type Settings = NonNullable<Fixture['scan']> & { width: number }

/** Runs in the browser: draws the page crooked, on greyish paper, with grain. */
async function degrade({ angleDeg, noise, contrast, width }: Settings): Promise<string[]> {
  // oxlint-disable-next-line typescript/ban-ts-comment
  // @ts-ignore served by the script below
  const pdfjs = await import('/build/pdf.min.mjs')
  pdfjs.GlobalWorkerOptions.workerSrc = '/build/pdf.worker.min.mjs'
  const doc = await pdfjs.getDocument({ url: '/document.pdf', standardFontDataUrl: '/standard_fonts/' }).promise
  let seed = 20261223
  const random = () => {
    seed = (seed * 1664525 + 1013904223) >>> 0
    return seed / 2 ** 32
  }
  const out: string[] = []
  for (let n = 1; n <= doc.numPages; n++) {
    const page = await doc.getPage(n)
    const viewport = page.getViewport({ scale: width / page.getViewport({ scale: 1 }).width })
    const height = Math.round(viewport.height)
    const flat = Object.assign(document.createElement('canvas'), { width, height })
    await page.render({ canvas: flat, viewport }).promise
    const scan = Object.assign(document.createElement('canvas'), { width, height })
    const ctx = scan.getContext('2d')!
    ctx.fillStyle = '#fff'
    ctx.fillRect(0, 0, width, height)
    ctx.translate(width / 2, height / 2)
    ctx.rotate((angleDeg * Math.PI) / 180)
    ctx.filter = 'blur(0.55px)'
    ctx.drawImage(flat, -width / 2, -height / 2)
    const pixels = ctx.getImageData(0, 0, width, height)
    for (let i = 0; i < pixels.data.length; i += 4) {
      const x = (i / 4) % width
      const shade = 238 - 14 * (x / width)
      const ink = (255 - pixels.data[i]!) * contrast
      const v = shade - ink * 0.88 + (random() - 0.5) * noise
      pixels.data[i] = v + 2
      pixels.data[i + 1] = v
      pixels.data[i + 2] = v - 5
    }
    ctx.putImageData(pixels, 0, 0)
    out.push(scan.toDataURL('image/jpeg', 0.62).split(',')[1]!)
  }
  return out
}

function turn(box: Box, angleDeg: number, aspect: number): Box {
  const [cx, cy] = [box.x + box.w / 2 - 0.5, (box.y + box.h / 2 - 0.5) * aspect]
  const a = (angleDeg * Math.PI) / 180
  const [x, y] = [cx * Math.cos(a) - cy * Math.sin(a), cx * Math.sin(a) + cy * Math.cos(a)]
  return { ...box, x: x + 0.5 - box.w / 2, y: y / aspect + 0.5 - box.h / 2 }
}

function turnBoxes(reading: RawReading, angleDeg: number, aspect: number): RawReading {
  return JSON.parse(JSON.stringify(reading), (key, value) => (key === 'box' && value ? turn(value as Box, angleDeg, aspect) : value))
}

/** Replaces the documents that ask for it with image-only PDFs, and moves their boxes to match. */
export async function scanFixtures(fixtures: Fixture[]): Promise<Fixture[]> {
  let current: Uint8Array = new Uint8Array()
  const server = createServer(async (req, res) => {
    const path = new URL(req.url!, 'http://x').pathname
    if (path === '/') return res.setHeader('content-type', 'text/html').end('<!doctype html>')
    if (path === '/document.pdf') return res.end(current)
    if (path.includes('..') || !/^\/(build|standard_fonts)\//.test(path)) return res.writeHead(404).end()
    if (path.endsWith('.mjs')) res.setHeader('content-type', 'text/javascript')
    res.end(await readFile(PDFJS + path.slice(1)).catch(() => ''))
  })
  await new Promise<void>((ok) => server.listen(0, '127.0.0.1', ok))
  const { port } = server.address() as { port: number }
  const browser = await chromium.launch({ ...(process.env.BROWSER_PATH && { executablePath: process.env.BROWSER_PATH }) })
  try {
    const out: Fixture[] = []
    for (const f of fixtures) {
      if (!f.scan) {
        out.push(f)
        continue
      }
      current = f.pdf
      const page = await browser.newPage()
      await page.goto(`http://127.0.0.1:${port}/`)
      const images = await page.evaluate(degrade, { ...f.scan, width: WIDTH })
      await page.close()
      const doc = await PDFDocument.create()
      doc.setTitle(`${f.title} (fictício, digitalizado)`)
      doc.setCreationDate(new Date(0))
      doc.setModificationDate(new Date(0))
      let aspect = 1
      for (const image of images) {
        const jpg = await doc.embedJpg(image)
        aspect = jpg.height / jpg.width
        doc.addPage([595.28, 595.28 * aspect]).drawImage(jpg, { x: 0, y: 0, width: 595.28, height: 595.28 * aspect })
      }
      out.push({ ...f, pdf: await doc.save(), reading: turnBoxes(f.reading, f.scan.angleDeg, aspect) })
    }
    return out
  } finally {
    await browser.close()
    server.close()
  }
}
