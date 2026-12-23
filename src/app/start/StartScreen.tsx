import { useEffect, useState } from 'react'
import { layout } from '../../core/geo/layout.ts'
import type { XY } from '../../core/geo/plane.ts'
import { interpret } from '../../core/parse/interpret.ts'
import { useText } from '../i18n/index.ts'
import { SAMPLE_IDS, sampleRecording, type SampleId } from '../state/samples.ts'
import { useStore } from '../state/store.ts'
import { DOCUMENTS, FileButton, PROJECTS } from '../ui/FileButton.tsx'

/** The plot's own outline, drawn from its reading. */
function Outline({ id }: { id: SampleId }) {
  const [points, setPoints] = useState<XY[]>([])
  useEffect(() => {
    let live = true
    void sampleRecording(id).then(({ reading }) => {
      if (live) setPoints(layout(interpret(reading)).points.filter((p) => p !== null))
    })
    return () => void (live = false)
  }, [id])
  if (points.length < 3) return <svg className="outline" viewBox="0 0 72 56" aria-hidden="true"><path className="lines" d="M20 16h32M20 24h32M20 32h32M20 40h18" /></svg>
  const [xs, ys] = [points.map((p) => p.x), points.map((p) => p.y)]
  const [x0, y1] = [Math.min(...xs), Math.max(...ys)]
  const [w, h] = [Math.max(...xs) - x0, y1 - Math.min(...ys)]
  const k = Math.min(64 / w, 48 / h)
  const at = (p: XY) => `${36 + (p.x - x0 - w / 2) * k} ${28 + (y1 - p.y - h / 2) * k}`
  return (
    <svg className="outline" viewBox="0 0 72 56" aria-hidden="true">
      <path d={`M${points.map(at).join('L')}Z`} />
    </svg>
  )
}

export function StartScreen() {
  const t = useText()
  const { openDocument, openSample, openProjectFile, showDialog, busy } = useStore()
  const [over, setOver] = useState(false)
  return (
    <main className="start">
      <section className="intro">
        <h1>{t.start.title}</h1>
        <p>{__DEMO__ ? t.start.leadDemo : t.start.lead}</p>
        {!__DEMO__ && (
          <>
            <div
              className={over ? 'drop over' : 'drop'}
              onDragOver={(e) => {
                e.preventDefault()
                setOver(true)
              }}
              onDragLeave={() => setOver(false)}
              onDrop={(e) => {
                e.preventDefault()
                setOver(false)
                const file = e.dataTransfer.files[0]
                if (file) void openDocument(file)
              }}
            >
              <strong>{busy === 'opening' ? t.start.opening : t.start.drop}</strong>
              <FileButton accept={DOCUMENTS} className="primary" onFile={(f) => void openDocument(f)}>
                {t.start.choose}
              </FileButton>
              <small>{t.start.local}</small>
            </div>
            <div className="row">
              <button type="button" className="secondary" onClick={() => showDialog('paste')}>
                {t.start.paste}
              </button>
              <FileButton accept={PROJECTS} className="secondary" onFile={(f) => void openProjectFile(f)}>
                {t.start.project}
              </FileButton>
            </div>
          </>
        )}
      </section>
      <section className="samples">
        <h2>{t.start.samples}</h2>
        <ul>
          {SAMPLE_IDS.map((id) => (
            <li key={id}>
              <button type="button" onClick={() => void openSample(id)}>
                <Outline id={id} />
                <span>
                  <strong>{t.samples[id]![0]}</strong>
                  <small>{t.samples[id]![1]}</small>
                </span>
              </button>
            </li>
          ))}
        </ul>
      </section>
    </main>
  )
}
