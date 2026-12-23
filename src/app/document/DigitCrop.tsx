import { useEffect, useRef } from 'react'
import { useText } from '../i18n/index.ts'
import { useStore } from '../state/store.ts'
import type { Box } from '../../core/model/types.ts'
import { paintMasks } from './prepare-page.ts'

/** In printed text a point or comma takes about half the width of a digit. */
const widthOf = (c: string) => (/\d/.test(c) ? 1 : 0.5)
const HEIGHT = 96

/** The number as it looks on the page, cut from the page itself, with one digit enlarged. */
export function DigitCrop({ box, text, at }: { box: Box; text: string; at: number }) {
  const t = useText()
  const { source, setups } = useStore()
  const ref = useRef<HTMLCanvasElement>(null)
  const setup = setups.find((s) => s.page === box.page)
  useEffect(() => {
    if (!source) return
    let live = true
    void (async () => {
      const page = paintMasks(await source.draw(box.page, 2400, setup?.turns ?? 0), setup?.masks ?? [])
      const canvas = ref.current
      if (!live || !canvas) return
      const chars = [...text]
      const total = chars.reduce((s, c) => s + widthOf(c), 0)
      const unit = (box.w * page.width) / total
      const before = (k: number) => chars.slice(0, k).reduce((s, c) => s + widthOf(c), 0) * unit
      // Six characters or fewer on each side keep the digit readable in a narrow card.
      const from = Math.max(0, at - 6)
      const to = Math.min(chars.length, at + 6)
      const left = box.x * page.width
      const top = box.y * page.height
      const h = box.h * page.height
      const pad = h * 0.3
      const [x0, x1, x2, x3] = [before(from), before(at), before(at + 1), before(to)]
      const ZOOM = 1.65
      const k = Math.min(1.1, (canvas.width - 16) / (x1 - x0 + (x2 - x1) * ZOOM + x3 - x2))
      const ctx = canvas.getContext('2d')!
      ctx.imageSmoothingQuality = 'high'
      const [r, g, b] = page.getContext('2d')!.getImageData(Math.max(0, left - 4), Math.max(0, top - 2), 1, 1).data
      ctx.fillStyle = `rgb(${r} ${g} ${b})`
      ctx.fillRect(0, 0, canvas.width, canvas.height)
      let x = (canvas.width - (x1 - x0 + (x2 - x1) * ZOOM + x3 - x2) * k) / 2
      const middle = canvas.height / 2
      const piece = (a: number, z: number, scale: number) => {
        const [w, tall] = [(z - a) * k * scale, (h + 2 * pad) * k * scale]
        ctx.drawImage(page, left + a, top - pad, z - a, h + 2 * pad, x, middle - tall / 2, w, tall)
        x += w
      }
      piece(x0, x1, 1)
      const start = x
      piece(x1, x2, ZOOM)
      ctx.globalCompositeOperation = 'screen'
      ctx.fillStyle = '#c93a22'
      ctx.fillRect(start, 0, x - start, canvas.height)
      ctx.globalCompositeOperation = 'source-over'
      piece(x2, x3, 1)
    })().catch(() => {
      // The page was closed while it was being drawn.
    })
    return () => void (live = false)
  }, [source, box, text, at, setup])
  return <canvas ref={ref} width={420} height={HEIGHT * 2} role="img" aria-label={t.card.crop(text)} />
}
