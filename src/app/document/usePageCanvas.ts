import { useEffect, useRef, useState } from 'react'
import type { Mask } from './prepare-page.ts'
import { paintMasks } from './prepare-page.ts'
import type { DocumentSource, Turns } from './source.ts'

/** Draws a page into a host element. The last drawing stays until the new one is ready. */
export function usePageCanvas(source: DocumentSource | null, page: number, width: number, turns: Turns, masks: Mask[] | null) {
  const host = useRef<HTMLDivElement>(null)
  const [aspect, setAspect] = useState(1.414)
  useEffect(() => {
    if (!source || width < 1) return
    let live = true
    const scale = Math.min(3, Math.max(1, window.devicePixelRatio || 1))
    void (async () => {
      const a = await source.aspect(page, turns)
      if (live) setAspect(a)
      const canvas = await source.draw(page, Math.round(width * scale), turns)
      if (!live) return
      host.current?.replaceChildren(masks ? paintMasks(canvas, masks) : canvas)
    })().catch(() => {
      // The page was closed while it was being drawn.
    })
    return () => void (live = false)
  }, [source, page, width, turns, masks])
  return { host, aspect }
}
