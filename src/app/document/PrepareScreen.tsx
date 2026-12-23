import { useRef, useState } from 'react'
import { MAX_PAGES } from '../../reader/http/protocol.ts'
import { useText } from '../i18n/index.ts'
import { useStore } from '../state/store.ts'
import { Turn } from '../ui/icons.tsx'
import { turnMask, type Mask, type PageSetup } from './prepare-page.ts'
import type { Turns } from './source.ts'
import { usePageCanvas } from './usePageCanvas.ts'

const NO_MASKS: Mask[] = []
const place = (m: Mask) => ({ left: `${m.x * 100}%`, top: `${m.y * 100}%`, width: `${m.w * 100}%`, height: `${m.h * 100}%` })

function Thumb({ setup, current, onOpen }: { setup: PageSetup; current: boolean; onOpen(): void }) {
  const t = useText()
  const { source, setSetup } = useStore()
  const { host, aspect } = usePageCanvas(source, setup.page, 120, setup.turns, setup.masks)
  return (
    <li className={current ? 'thumb current' : 'thumb'}>
      <button type="button" aria-current={current} aria-label={t.prepare.page(setup.page)} onClick={onOpen}>
        <div ref={host} style={{ aspectRatio: `1 / ${aspect}` }} />
      </button>
      <label>
        <input type="checkbox" checked={setup.send} aria-label={`${t.prepare.include}: ${setup.page}`} onChange={(e) => setSetup(setup.page, { send: e.target.checked })} />
        {setup.page}
      </label>
    </li>
  )
}

/** The large page. Dragging over it draws a cover. */
function MaskEditor({ setup }: { setup: PageSetup }) {
  const { source, addMask } = useStore()
  const { host, aspect } = usePageCanvas(source, setup.page, 760, setup.turns, NO_MASKS)
  const area = useRef<HTMLDivElement>(null)
  const [draft, setDraft] = useState<{ from: [number, number]; mask: Mask } | null>(null)
  const at = (e: React.PointerEvent): [number, number] => {
    const r = area.current!.getBoundingClientRect()
    const clamp = (v: number) => Math.min(1, Math.max(0, v))
    return [clamp((e.clientX - r.left) / r.width), clamp((e.clientY - r.top) / r.height)]
  }
  return (
    <div
      ref={area}
      className="mask-area"
      data-testid="mask-area"
      style={{ aspectRatio: `1 / ${aspect}` }}
      onPointerDown={(e) => {
        e.currentTarget.setPointerCapture(e.pointerId)
        const [x, y] = at(e)
        setDraft({ from: [x, y], mask: { x, y, w: 0, h: 0 } })
      }}
      onPointerMove={(e) => {
        if (!draft) return
        const [x, y] = at(e)
        const [fx, fy] = draft.from
        setDraft({ from: draft.from, mask: { x: Math.min(x, fx), y: Math.min(y, fy), w: Math.abs(x - fx), h: Math.abs(y - fy) } })
      }}
      onPointerUp={() => {
        if (draft && draft.mask.w > 0.004 && draft.mask.h > 0.003) addMask(setup.page, draft.mask)
        setDraft(null)
      }}
    >
      <div ref={host} />
      {[...setup.masks, ...(draft ? [draft.mask] : [])].map((m, i) => (
        <i key={i} className="mask" style={place(m)} />
      ))}
    </div>
  )
}

export function PrepareScreen() {
  const t = useText()
  const { setups, page, goToPage, setSetup, sendPages, cancelReading, busy, status, showDialog } = useStore()
  const setup = setups.find((s) => s.page === page) ?? setups[0]
  if (!setup) return null
  const count = setups.filter((s) => s.send).length
  const reading = busy !== null && busy !== 'opening'
  const ready = status?.ready === true
  return (
    <main className="prepare">
      <ul className="thumbs">
        {setups.map((s) => (
          <Thumb key={s.page} setup={s} current={s.page === setup.page} onOpen={() => goToPage(s.page)} />
        ))}
      </ul>
      <div className="stage">
        <div className="toolbar">
          <span>{t.prepare.page(setup.page)}</span>
          {setup.masks.length > 0 && <small>{t.prepare.masks(setup.masks.length)}</small>}
          <span className="spacer" />
          {setup.masks.length > 0 && (
            <button type="button" onClick={() => setSetup(setup.page, { masks: [] })}>
              {t.prepare.clearMasks}
            </button>
          )}
          <button type="button" onClick={() => setSetup(setup.page, { turns: ((setup.turns + 1) % 4) as Turns, masks: setup.masks.map(turnMask) })}>
            <Turn /> {t.prepare.turn}
          </button>
        </div>
        <MaskEditor key={`${setup.page}:${setup.turns}`} setup={setup} />
      </div>
      <aside>
        <h1>{t.prepare.title}</h1>
        <p>{t.prepare.maskHint}</p>
        {status === undefined ? null : ready ? (
          <div className="notice">
            <h2>{t.prepare.noticeTitle}</h2>
            <p>{t.prepare.notice(count)}</p>
            <p>{t.prepare.retention(status.model)}</p>
            {count > MAX_PAGES && <p className="error-text">{t.prepare.tooMany(MAX_PAGES)}</p>}
          </div>
        ) : (
          <div className="notice off">
            <h2>{t.prepare.noKeyTitle}</h2>
            <p>{status === null ? t.prepare.noServer : t.prepare.noKey}</p>
          </div>
        )}
        {reading ? (
          <div className="progress" role="status">
            <progress value={busy.done} max={busy.total} />
            <span>{t.prepare.reading(busy.done, busy.total)}</span>
            <button type="button" className="secondary" onClick={cancelReading}>
              {t.common.cancel}
            </button>
          </div>
        ) : (
          <div className="stack">
            {ready && (
              <button type="button" className="primary" disabled={count === 0 || count > MAX_PAGES} onClick={() => void sendPages()}>
                {t.prepare.send(count)}
              </button>
            )}
            <button type="button" className={ready ? 'secondary' : 'primary'} onClick={() => showDialog('paste')}>
              {t.prepare.manual}
            </button>
          </div>
        )}
      </aside>
    </main>
  )
}
