import type { Suggestion } from '../../core/model/types.ts'
import { DigitCrop } from '../document/DigitCrop.tsx'
import { useText } from '../i18n/index.ts'
import { useStore } from '../state/store.ts'

/** Asks about one digit. The change happens only when the user says so. */
export function CorrectionCard({ suggestion }: { suggestion: Suggestion }) {
  const t = useText()
  const { work, accept, refuse, source } = useStore()
  if (!work) return null
  const { vertices } = work.state.parcel
  const i = vertices.findIndex((v) => v.id === suggestion.vertexId)
  const value = vertices[i]?.[suggestion.field]
  const read = value?.source?.text
  if (!value || !read) return null
  const at = [...read].findIndex((c, k) => c !== suggestion.text[k])
  const [good, wrong] = [suggestion.text[at]!, read[at]!]
  const label = (k: number) => vertices[(k + vertices.length) % vertices.length]!.label
  const box = value.source!.box
  return (
    <div className="card" role="group" aria-label={t.card.question(good, wrong)}>
      {source && box ? (
        <DigitCrop box={box} text={read} at={at} />
      ) : (
        <div className="digit" aria-hidden="true">
          {suggestion.text.slice(Math.max(0, at - 6), at)}
          <b>{good}</b>
          {suggestion.text.slice(at + 1)}
        </div>
      )}
      <div className="question">
        <h3>{t.card.question(good, wrong)}</h3>
        <p>{t.card.explain(good, wrong, label(i - 1), label(i + 1))}</p>
        <div className="row">
          <button type="button" className="primary" onClick={() => accept(suggestion)}>
            {t.card.accept(good)}
          </button>
          <button type="button" className="secondary" onClick={() => refuse(suggestion)}>
            {t.card.refuse(wrong)}
          </button>
        </div>
      </div>
    </div>
  )
}
