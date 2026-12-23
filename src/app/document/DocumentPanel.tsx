import { useEffect, useMemo, useRef, useState, type ReactNode } from 'react'
import type { Box } from '../../core/model/types.ts'
import { useText } from '../i18n/index.ts'
import { marksOf } from '../state/marks.ts'
import { useStore } from '../state/store.ts'
import { DOCUMENTS, FileButton } from '../ui/FileButton.tsx'
import { Left, Minus, Plus, Right } from '../ui/icons.tsx'
import { useSize } from '../ui/useSize.ts'
import type { Mask } from './prepare-page.ts'
import { usePageCanvas } from './usePageCanvas.ts'

const NO_MASKS: Mask[] = []
const place = (b: Box) => ({ left: `${b.x * 100}%`, top: `${b.y * 100}%`, width: `${b.w * 100}%`, height: `${b.h * 100}%` })

/** `card` appears on the page, right under the vertex it is about. */
export function DocumentPanel({ card, cardVertex }: { card: ReactNode; cardVertex: string | null }) {
  const t = useText()
  const { source, setups, page, goToPage, work, selected, select, attachDocument } = useStore()
  const scroller = useRef<HTMLDivElement>(null)
  const { width: room } = useSize(scroller)
  const [zoom, setZoom] = useState(1)
  const setup = setups.find((s) => s.page === page)
  const width = Math.max(0, room - 40) * zoom
  const { host, aspect } = usePageCanvas(source, page, width, setup?.turns ?? 0, setup?.masks ?? NO_MASKS)
  const marks = useMemo(() => work && marksOf(work), [work])

  // Added vertices ("n1") have no place on the page, and deleted ones lose their highlight.
  const vertices = useMemo(() => {
    if (!work) return []
    return work.state.parcel.vertices.flatMap((v) => {
      const i = v.id.startsWith('v') ? Number(v.id.slice(1)) - 1 : -1
      const raw = work.reading.vertices[i]
      const leg = work.reading.legs[i]
      const own = [raw?.label, raw?.first, raw?.second, raw?.altitude].flatMap((p) => (p?.box ? [p.box] : []))
      const measures = [leg?.bearing, leg?.distance].flatMap((p) => (p?.box ? [p.box] : []))
      return [{ id: v.id, label: v.label, own: own.length ? own : measures, measures }]
    })
  }, [work])

  const cardBoxes = vertices.find((v) => v.id === cardVertex)?.own.filter((b) => b.page === page) ?? []
  const cardTop = cardBoxes.length ? Math.max(...cardBoxes.map((b) => b.y + b.h)) : null

  useEffect(() => {
    if (!selected) return
    const el = scroller.current?.querySelector<HTMLElement>(`[data-vertex="${selected}"]`)
    const box = scroller.current
    if (!el || !box) return
    const [r, s] = [el.getBoundingClientRect(), box.getBoundingClientRect()]
    if (r.top < s.top + 40 || r.bottom > s.bottom - 200) box.scrollTo({ top: box.scrollTop + r.top - s.top - s.height * 0.4, behavior: 'smooth' })
  }, [selected, page, aspect])

  return (
    <section className="document" aria-label={source ? t.document.page(page, source.pageCount) : t.document.none}>
      <div className="toolbar">
        {source && (
          <>
            <span>{t.document.page(page, source.pageCount)}</span>
            <span className="spacer" />
            {source.pageCount > 1 && (
              <>
                <button type="button" className="icon" aria-label={t.document.previous} disabled={page <= 1} onClick={() => goToPage(page - 1)}>
                  <Left />
                </button>
                <button type="button" className="icon" aria-label={t.document.next} disabled={page >= source.pageCount} onClick={() => goToPage(page + 1)}>
                  <Right />
                </button>
              </>
            )}
            <button type="button" className="icon" aria-label={t.document.zoomOut} disabled={zoom <= 1} onClick={() => setZoom((z) => Math.max(1, z / 1.25))}>
              <Minus />
            </button>
            <button type="button" className="icon" aria-label={t.document.zoomIn} disabled={zoom >= 3} onClick={() => setZoom((z) => Math.min(3, z * 1.25))}>
              <Plus />
            </button>
          </>
        )}
      </div>
      <div className="scroller" ref={scroller}>
        {source ? (
          <div className="sheet" style={{ width, height: width * aspect }}>
            <div ref={host} className="canvas-host" />
            {vertices.map((v) => {
              const mark = marks?.vertex.get(v.id)
              const active = v.id === selected
              const boxes = [...v.own, ...(active && v.own !== v.measures ? v.measures : [])]
              return boxes.map((b, k) =>
                b.page !== page ? null : (
                  <button
                    key={`${v.id}:${k}`}
                    type="button"
                    tabIndex={k === 0 ? 0 : -1}
                    data-vertex={v.id}
                    className={['highlight', mark, active && 'active'].filter(Boolean).join(' ')}
                    style={place(b)}
                    aria-label={t.document.vertex(v.label)}
                    onClick={() => select(v.id)}
                  />
                ),
              )
            })}
            {card && cardTop !== null && (
              <div className="card-anchor" style={{ top: `calc(${cardTop * 100}% + 8px)` }}>
                {card}
              </div>
            )}
          </div>
        ) : (
          <div className="no-page">
            {card}
            <strong>{t.document.none}</strong>
            {work?.provenance === 'project' && <p>{t.document.noneHint}</p>}
            {!__DEMO__ && (
              <FileButton accept={DOCUMENTS} className="secondary" onFile={(f) => void attachDocument(f)}>
                {t.document.attach}
              </FileButton>
            )}
          </div>
        )}
        {source && card && cardTop === null && cardBoxes.length === 0 && !vertices.find((v) => v.id === cardVertex)?.own.length && <div className="card-loose">{card}</div>}
      </div>
    </section>
  )
}
