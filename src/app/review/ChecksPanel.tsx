import { useState } from 'react'
import { CHECK_ORDER, details, headline } from '../../core/checks/index.ts'
import type { CheckId, Finding, Level } from '../../core/model/types.ts'
import { useText } from '../i18n/index.ts'
import { useStore } from '../state/store.ts'
import { Check, Dash, Sliders, Warning } from '../ui/icons.tsx'

const MAIN: CheckId[] = ['segments', 'area', 'perimeter', 'closure', 'reference']
const icon: Record<Level, () => React.JSX.Element> = { ok: Check, attention: Warning, error: Warning, 'not-applicable': Dash }

export function ChecksPanel() {
  const t = useText()
  const { work, select, showDialog } = useStore()
  const [open, setOpen] = useState<CheckId | null>(null)
  if (!work) return null
  const { findings } = work.analysis
  const say = (f: Finding) => t.findings[f.messageKey]?.(f.values) ?? [f.messageKey]
  const levels = CHECK_ORDER.map((id) => headline(findings, id).level)
  const clean = work.state.parcel.vertices.length > 0 && !levels.some((l) => l === 'error' || l === 'attention')

  const row = (id: CheckId, small: boolean) => {
    const head = headline(findings, id)
    const more = details(findings, id)
    const [main, note] = say(head)
    const Icon = icon[head.level]
    const title = (
      <>
        <span className="name">
          <Icon />
          {t.checks.names[id]}
          <span className="sr">, {t.checks.levels[head.level]}</span>
        </span>
        <span className="value">
          {main} {note && <small>{note}</small>}
        </span>
      </>
    )
    return (
      <li key={id} className={`${head.level}${small ? ' small' : ''}`} data-check={id} data-level={head.level}>
        {more.length ? (
          <button type="button" aria-expanded={open === id} title={t.checks.details} onClick={() => setOpen(open === id ? null : id)}>
            {title}
          </button>
        ) : (
          <div>{title}</div>
        )}
        {open === id && (
          <ul>
            {more.map((f, i) => {
              const [text, quiet] = say(f)
              return (
                <li key={i}>
                  <button type="button" onClick={() => select(f.vertexIds[0] ?? null)}>
                    {text}
                    {quiet && <small>{quiet}</small>}
                  </button>
                </li>
              )
            })}
          </ul>
        )}
      </li>
    )
  }

  const others = CHECK_ORDER.filter((id) => !MAIN.includes(id))
  return (
    <section className="checks" aria-label={t.checks.title}>
      <header>
        <h2>{t.checks.title}</h2>
        <button type="button" className="quiet" onClick={() => showDialog('settings')}>
          <Sliders /> {t.checks.settings}
        </button>
      </header>
      <ul>
        {MAIN.map((id) => row(id, false))}
        {others.map((id) => row(id, headline(findings, id).level === 'ok' || headline(findings, id).level === 'not-applicable'))}
      </ul>
      {clean && <p className="clean">{t.checks.clean}</p>}
    </section>
  )
}
