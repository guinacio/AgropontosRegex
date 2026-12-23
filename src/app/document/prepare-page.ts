import type { PageImage } from '../../core/model/types.ts'
import { pageSize } from '../../reader/image-size.ts'
import type { DocumentSource, Turns } from './source.ts'

/** A blacked-out area, in fractions of the page as it is shown. */
export type Mask = { x: number; y: number; w: number; h: number }
export type PageSetup = { page: number; send: boolean; turns: Turns; masks: Mask[] }

/** Masks follow the page when it is turned a quarter to the right. */
export const turnMask = ({ x, y, w, h }: Mask): Mask => ({ x: 1 - y - h, y: x, w: h, h: w })

export function paintMasks(canvas: HTMLCanvasElement, masks: Mask[]): HTMLCanvasElement {
  const ctx = canvas.getContext('2d')!
  ctx.fillStyle = '#1b1d1f'
  for (const m of masks) ctx.fillRect(m.x * canvas.width, m.y * canvas.height, m.w * canvas.width, m.h * canvas.height)
  return canvas
}

/** The exact image that leaves the browser. The black areas replace the pixels under them. */
export async function pageImage(source: DocumentSource, setup: PageSetup): Promise<PageImage> {
  const { width, height } = pageSize(await source.aspect(setup.page, setup.turns))
  const drawn = await source.draw(setup.page, width, setup.turns)
  const flat = Object.assign(document.createElement('canvas'), { width, height })
  const ctx = flat.getContext('2d')!
  ctx.fillStyle = '#fff'
  ctx.fillRect(0, 0, width, height)
  ctx.drawImage(drawn, 0, 0)
  paintMasks(flat, setup.masks)
  const data = flat.toDataURL('image/jpeg', 0.9).split(',')[1]!
  return { page: setup.page, width, height, mediaType: 'image/jpeg', data }
}
