import { useRef, useState } from 'react'
import { flushSync } from 'react-dom'
import { MAX_PAGES } from '../../reader/http/protocol.ts'
import { useText } from '../i18n/index.ts'
import { useStore } from '../state/store.ts'
import { Plus, Turn } from '../ui/icons.tsx'
import { turnMask, type Mask, type PageSetup } from './prepare-page.ts'
import type { Turns } from './source.ts'
import { usePageCanvas } from './usePageCanvas.ts'

const NO_MASKS: Mask[] = []
const inside = (v: number) => Math.min(1, Math.max(0, v))
const place = (m: Mask) => ({ left: `${m.x * 100}%`, top: `${m.y * 100}%`, width: `${m.w * 100}%`, height: `${m.h * 100}%` })

function Thumb({ setup, current, locked, onOpen }: { setup: PageSetup; current: boolean; locked: boolean; onOpen(): void }) {
  const t = useText()
  const { source, setSetup } = useStore()
  const { host, aspect } = usePageCanvas(source, setup.page, 120, setup.turns, setup.masks)
  return (
    <li className={current ? 'thumb current' : 'thumb'}>
      <button type="button" aria-current={current} aria-label={t.prepare.page(setup.page)} onClick={onOpen}>
        <div ref={host} style={{ aspectRatio: `1 / ${aspect}` }} />
      </button>
      <label>
        <input type="checkbox" disabled={locked} checked={setup.send} aria-label={`${t.prepare.include}: ${setup.page}`} onChange={(e) => setSetup(setup.page, { send: e.target.checked })} />
        {setup.page}
      </label>
    </li>
  )
}

type Drag = { pointer: number; from: [number, number]; mask: Mask }

/** The large page. Dragging over it draws a cover. Covers can also be moved and resized from the keyboard. */
function MaskEditor({ setup, locked }: { setup: PageSetup; locked: boolean }) {
  const t = useText()
  const { source, addMask, setSetup } = useStore()
  const { host, aspect } = usePageCanvas(source, setup.page, 760, setup.turns, NO_MASKS)
  const area = useRef<HTMLDivElement>(null)
  const drag = useRef<Drag | null>(null)
  const [draft, setDraft] = useState<Mask | null>(null)
  const at = (e: React.PointerEvent): [number, number] => {
    const r = area.current!.getBoundingClientRect()
    return [inside((e.clientX - r.left) / r.width), inside((e.clientY - r.top) / r.height)]
  }
  // A drag the system interrupts keeps its cover: what was seen as covered must not be sent.
  const finish = (e: React.PointerEvent) => {
    const d = drag.current
    if (d?.pointer !== e.pointerId) return
    drag.current = null
    setDraft(null)
    if (d.mask.w > 0.004 && d.mask.h > 0.003) addMask(setup.page, d.mask)
  }
  const change = (index: number, mask: Mask | null) => setSetup(setup.page, { masks: setup.masks.flatMap((m, i) => (i === index ? (mask ? [mask] : []) : [m])) })
  const keys = (e: React.KeyboardEvent, i: number, m: Mask) => {
    if (e.key === 'Delete' || e.key === 'Backspace') {
      e.preventDefault()
      change(i, null)
      return
    }
    const step = { ArrowLeft: [-0.01, 0], ArrowRight: [0.01, 0], ArrowUp: [0, -0.01], ArrowDown: [0, 0.01] }[e.key]
    if (!step) return
    e.preventDefault()
    const [dx, dy] = step as [number, number]
    change(i, e.shiftKey
      ? { ...m, w: Math.min(1 - m.x, Math.max(0.02, m.w + dx)), h: Math.min(1 - m.y, Math.max(0.01, m.h + dy)) }
      : { ...m, x: Math.min(1 - m.w, Math.max(0, m.x + dx)), y: Math.min(1 - m.h, Math.max(0, m.y + dy)) })
  }
  return (
    <div
      ref={area}
      className="mask-area"
      data-testid="mask-area"
      style={{ aspectRatio: `1 / ${aspect}` }}
      onPointerDown={(e) => {
        if (locked || drag.current || !e.isPrimary || e.button !== 0) return
        e.currentTarget.setPointerCapture(e.pointerId)
        const [x, y] = at(e)
        drag.current = { pointer: e.pointerId, from: [x, y], mask: { x, y, w: 0, h: 0 } }
      }}
      onPointerMove={(e) => {
        const d = drag.current
        if (d?.pointer !== e.pointerId) return
        const [x, y] = at(e)
        const [fx, fy] = d.from
        d.mask = { x: Math.min(x, fx), y: Math.min(y, fy), w: Math.abs(x - fx), h: Math.abs(y - fy) }
        setDraft(d.mask)
      }}
      onPointerUp={finish}
      onPointerCancel={finish}
      onLostPointerCapture={finish}
    >
      <div ref={host} />
      {setup.masks.map((m, i) => (
        <button key={i} type="button" className="mask" disabled={locked} aria-label={t.prepare.mask(i + 1)} title={t.prepare.mask(i + 1)} style={place(m)} onKeyDown={(e) => keys(e, i, m)} />
      ))}
      {draft && <i className="mask draft" style={place(draft)} />}
    </div>
  )
}

export function PrepareScreen() {
  const t = useText()
  const { setups, page, goToPage, setSetup, addMask, sendPages, cancelReading, busy, status, showDialog } = useStore()
  const stage = useRef<HTMLDivElement>(null)
  const setup = setups.find((s) => s.page === page) ?? setups[0]
  if (!setup) return null
  const count = setups.filter((s) => s.send).length
  const reading = busy !== null && busy !== 'opening'
  const ready = status?.ready === true
  return (
    <main className="prepare">
      <ul className="thumbs">
        {setups.map((s) => (
          <Thumb key={s.page} setup={s} current={s.page === setup.page} locked={reading} onOpen={() => goToPage(s.page)} />
        ))}
      </ul>
      <div className="stage" ref={stage}>
        <div className="toolbar">
          <span>{t.prepare.page(setup.page)}</span>
          {setup.masks.length > 0 && <small>{t.prepare.masks(setup.masks.length)}</small>}
          <span className="spacer" />
          {setup.masks.length > 0 && (
            <button type="button" disabled={reading} onClick={() => setSetup(setup.page, { masks: [] })}>
              {t.prepare.clearMasks}
            </button>
          )}
          <button
            type="button"
            disabled={reading}
            onClick={() => {
              flushSync(() => addMask(setup.page, { x: 0.35, y: 0.2, w: 0.3, h: 0.03 }))
              stage.current?.querySelector<HTMLElement>('button.mask:last-of-type')?.focus()
            }}
          >
            <Plus /> {t.prepare.addMask}
          </button>
          <button type="button" disabled={reading} onClick={() => setSetup(setup.page, { turns: ((setup.turns + 1) % 4) as Turns, masks: setup.masks.map(turnMask) })}>
            <Turn /> {t.prepare.turn}
          </button>
        </div>
        <MaskEditor key={`${setup.page}:${setup.turns}`} setup={setup} locked={reading} />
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
