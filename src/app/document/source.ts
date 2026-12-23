import * as pdfjs from 'pdfjs-dist'
// oxlint-disable-next-line import/default -- Vite turns ?url into the file's address
import workerUrl from 'pdfjs-dist/build/pdf.worker.min.mjs?url'

pdfjs.GlobalWorkerOptions.workerSrc = workerUrl
const FILES = new URL('pdfjs/', document.baseURI).href

export type Turns = 0 | 1 | 2 | 3
/** A document the browser can draw. Nothing here talks to a server. */
export interface DocumentSource {
  readonly pageCount: number
  /** Height divided by width, after the quarter turns. */
  aspect(page: number, turns: Turns): Promise<number>
  /** Draws a page into a new canvas of this width. */
  draw(page: number, width: number, turns: Turns): Promise<HTMLCanvasElement>
  /** The embedded text of a page, or "" for a scan. */
  text(page: number): Promise<string>
  close(): void
}

export class OpenError extends Error {
  readonly reason: 'type' | 'damaged' | 'password'
  constructor(reason: 'type' | 'damaged' | 'password') {
    super(reason)
    this.reason = reason
  }
}

const canvasOf = (width: number, height: number) => Object.assign(document.createElement('canvas'), { width: Math.max(1, Math.round(width)), height: Math.max(1, Math.round(height)) })

export async function openPdf(data: Uint8Array): Promise<DocumentSource> {
  const task = pdfjs.getDocument({ data, standardFontDataUrl: `${FILES}standard_fonts/`, wasmUrl: `${FILES}wasm/`, cMapUrl: `${FILES}cmaps/`, iccUrl: `${FILES}iccs/`, cMapPacked: true })
  const doc = await task.promise.catch((e: Error) => {
    throw new OpenError(e.name === 'PasswordException' ? 'password' : 'damaged')
  })
  const viewportOf = async (n: number, turns: Turns, scale = 1) => {
    const page = await doc.getPage(n)
    return { page, viewport: page.getViewport({ scale, rotation: (page.rotate + turns * 90) % 360 }) }
  }
  return {
    pageCount: doc.numPages,
    async aspect(n, turns) {
      const { viewport } = await viewportOf(n, turns)
      return viewport.height / viewport.width
    },
    async draw(n, width, turns) {
      const base = await viewportOf(n, turns)
      const { page, viewport } = await viewportOf(n, turns, width / base.viewport.width)
      const canvas = canvasOf(width, viewport.height)
      await page.render({ canvas, viewport }).promise
      return canvas
    },
    async text(n) {
      const content = await (await doc.getPage(n)).getTextContent()
      return content.items.map((i) => ('str' in i ? i.str : '')).join(' ')
    },
    close: () => void task.destroy(),
  }
}

export async function openImage(file: Blob): Promise<DocumentSource> {
  const bitmap = await createImageBitmap(file).catch(() => {
    throw new OpenError('damaged')
  })
  const size = (turns: Turns) => (turns % 2 ? [bitmap.height, bitmap.width] : [bitmap.width, bitmap.height]) as [number, number]
  return {
    pageCount: 1,
    async aspect(_, turns) {
      const [w, h] = size(turns)
      return h / w
    },
    async draw(_, width, turns) {
      const [w, h] = size(turns)
      const canvas = canvasOf(width, (width * h) / w)
      const ctx = canvas.getContext('2d')!
      ctx.imageSmoothingQuality = 'high'
      ctx.translate(canvas.width / 2, canvas.height / 2)
      ctx.rotate((turns * Math.PI) / 2)
      const k = canvas.width / w
      ctx.drawImage(bitmap, (-bitmap.width * k) / 2, (-bitmap.height * k) / 2, bitmap.width * k, bitmap.height * k)
      return canvas
    },
    text: async () => '',
    close: () => bitmap.close(),
  }
}

/** Decides by content, not by file name. */
export async function openFile(file: Blob): Promise<DocumentSource> {
  const head = new Uint8Array(await file.slice(0, 1024).arrayBuffer())
  const ascii = String.fromCharCode(...head)
  if (ascii.includes('%PDF-')) return openPdf(new Uint8Array(await file.arrayBuffer()))
  if ((head[0] === 0x89 && ascii.startsWith('PNG', 1)) || (head[0] === 0xff && head[1] === 0xd8)) return openImage(file)
  throw new OpenError('type')
}
