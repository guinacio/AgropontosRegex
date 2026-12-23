import { useEffect, useLayoutEffect, useMemo, useRef, useState } from 'react'
import { editText, readField, type EditableField } from '../../core/edit/edits.ts'
import { MAX_TEXT } from '../../core/model/schema.ts'
import { formatAzimuth } from '../../core/parse/angle.ts'
import { formatCoordinate, formatNumber, formatValue } from '../../core/model/format.ts'
import type { Value } from '../../core/model/types.ts'
import { useText } from '../i18n/index.ts'
import { marksOf } from '../state/marks.ts'
import { useStore } from '../state/store.ts'
import { Check, DownArrow, Plus, Trash, Up } from '../ui/icons.tsx'

type Cell = { row: string; field: EditableField }

function Editor({ initial, valid, onDone, label }: { initial: string; valid(text: string): boolean; onDone(text: string | null, move?: 1 | 0 | -1): void; label: string }) {
  const t = useText()
  const [text, setText] = useState(initial)
  const done = useRef(false)
  const ok = valid(text)
  const finish = (value: string | null, move?: 1 | 0 | -1) => {
    if (done.current) return
    done.current = true
    onDone(value, move)
  }
  return (
    <input
      autoFocus
      size={1}
      maxLength={MAX_TEXT}
      value={text}
      aria-label={label}
      aria-invalid={!ok}
      title={ok ? undefined : t.table.invalid}
      onFocus={(e) => e.target.select()}
      onChange={(e) => setText(e.target.value)}
      onBlur={() => finish(ok ? text : null)}
      onKeyDown={(e) => {
        e.stopPropagation()
        if (e.key === 'Escape') finish(null, 0)
        if (e.key === 'Enter' && ok) finish(text, e.shiftKey ? -1 : 1)
      }}
    />
  )
}

export function PointsTable() {
  const t = useText()
  const { work, selected, select, edit, addVertex } = useStore()
  const [editing, setEditing] = useState<Cell | null>(null)
  const body = useRef<HTMLTableSectionElement>(null)
  const marks = useMemo(() => marksOf(work!), [work])
  const { state, analysis, reading } = work!
  const { parcel } = state
  const { crs, vertices, legs } = parcel
  const geographic = crs.kind === 'geographic'
  const hasAltitude = vertices.some((v) => v.altitude)
  const fields: EditableField[] = ['label', 'a', 'b', ...(hasAltitude ? (['altitude'] as const) : []), 'bearing', 'distance', 'neighbour']

  useEffect(() => {
    if (selected) body.current?.querySelector(`[data-row="${selected}"]`)?.scrollIntoView({ block: 'nearest' })
  }, [selected])

  const focusCell = ({ row, field }: Cell) => body.current?.querySelector<HTMLElement>(`[data-row="${row}"] [data-field="${field}"]`)?.focus()
  // After an edit the cell only exists once the table is drawn again.
  const next = useRef<Cell | null>(null)
  useLayoutEffect(() => {
    if (!next.current || editing) return
    focusCell(next.current)
    next.current = null
  })
  const names: Record<EditableField, string> = {
    label: t.table.vertex, a: geographic ? t.table.lon : t.table.e, b: geographic ? t.table.lat : t.table.n, altitude: t.table.altitude, bearing: t.table.bearing, distance: t.table.distance, neighbour: t.table.neighbour,
  }

  const move = (e: React.KeyboardEvent, row: string, field: EditableField) => {
    const i = vertices.findIndex((v) => v.id === row)
    const c = fields.indexOf(field)
    const steps: Record<string, [number, number]> = { ArrowUp: [-1, 0], ArrowDown: [1, 0], ArrowLeft: [0, -1], ArrowRight: [0, 1] }
    const s = steps[e.key]
    if (s) {
      const [target, to] = [vertices[i + s[0]], fields[c + s[1]]]
      if (target && to) {
        e.preventDefault()
        select(target.id)
        focusCell({ row: target.id, field: to })
      }
    } else if (e.key === 'Enter' || e.key === 'F2') {
      e.preventDefault()
      setEditing({ row, field })
    }
  }

  const cell = (row: string, field: EditableField, shown: string, extra: { value?: Value | null; derived?: boolean } = {}) => {
    const mark = marks.cell.get(`${row}:${field}`)
    const { value, derived } = extra
    const label = vertices.find((v) => v.id === row)!.label
    const text = field === 'label' || field === 'neighbour' ? shown : value ? editText(state, reading, field, value) : ''
    const title = derived ? t.table.derived : value?.edited && value.source ? t.table.printed(value.source.text) : undefined
    const open = editing?.row === row && editing.field === field
    return (
      <td key={field} className={[mark, derived && 'derived', value?.edited && 'edited', field === 'neighbour' && 'left', field === 'label' && 'left strong'].filter(Boolean).join(' ')}>
        {open ? (
          <Editor
            initial={text}
            label={`${names[field]}, ${label}`}
            valid={(s) => field === 'label' || field === 'neighbour' || s.trim() === '' || readField(state, reading, field, s) !== null}
            onDone={(typed, step) => {
              setEditing(null)
              if (typed !== null && typed.trim() !== text.trim()) edit({ type: 'field', vertexId: row, field, text: typed })
              // Leaving with the mouse keeps the focus where the user clicked.
              if (step === undefined) return
              const i = vertices.findIndex((v) => v.id === row)
              const target = vertices[i + step]?.id ?? row
              select(target)
              next.current = { row: target, field }
            }}
          />
        ) : (
          <button type="button" data-field={field} tabIndex={selected === row || (!selected && row === vertices[0]!.id) ? 0 : -1} title={title} aria-label={`${names[field]}, ${label}: ${shown}`} onClick={() => select(row)} onDoubleClick={() => setEditing({ row, field })} onKeyDown={(e) => move(e, row, field)}>
            {shown || <span className="blank">–</span>}
          </button>
        )}
      </td>
    )
  }

  const index = vertices.findIndex((v) => v.id === selected)
  const chosen = vertices[index]
  const inDoubt = chosen && ['a', 'b', 'altitude', 'bearing', 'distance'].some((f) => marks.cell.get(`${chosen.id}:${f}`) === 'attention')
  const toFix = [...marks.vertex.values()].filter((m) => m === 'error').length
  const step = Math.max(...vertices.flatMap((v) => [v.a?.step ?? 0, v.b?.step ?? 0]), geographic ? 1e-3 / 3600 : 0.01)

  return (
    <section className="points" aria-label={t.table.title}>
      <header>
        <h2>{t.table.title}</h2>
        <span>{vertices.length > 0 && t.table.count(vertices.length, toFix)}</span>
        <span className="spacer" />
        {chosen && (
          <div className="tools" role="toolbar" aria-label={chosen.label}>
            {inDoubt && (
              <button type="button" onClick={() => edit({ type: 'confirm', vertexId: chosen.id })}>
                <Check /> {t.table.confirm}
              </button>
            )}
            <button type="button" className="icon" aria-label={t.table.up} title={t.table.up} disabled={index === 0} onClick={() => edit({ type: 'move', vertexId: chosen.id, by: -1 })}>
              <Up />
            </button>
            <button type="button" className="icon" aria-label={t.table.down} title={t.table.down} disabled={index === vertices.length - 1} onClick={() => edit({ type: 'move', vertexId: chosen.id, by: 1 })}>
              <DownArrow />
            </button>
            <button
              type="button"
              className="icon"
              aria-label={t.table.remove}
              title={t.table.remove}
              onClick={() => {
                edit({ type: 'delete', vertexId: chosen.id })
                select(vertices[index + 1]?.id ?? vertices[index - 1]?.id ?? null)
              }}
            >
              <Trash />
            </button>
          </div>
        )}
        <button type="button" className="quiet" onClick={() => addVertex(selected ?? vertices.at(-1)?.id ?? null)}>
          <Plus /> {t.table.add}
        </button>
      </header>
      {vertices.length === 0 ? (
        <div className="empty">
          <strong>{t.table.emptyTitle}</strong>
          <p>{t.table.empty}</p>
        </div>
      ) : (
        <div className="table-scroll">
          <table>
            <thead>
              <tr>
                <th className="left">{names.label}</th>
                <th>{names.a}</th>
                <th>{names.b}</th>
                {hasAltitude && <th>{names.altitude}</th>}
                <th>{names.bearing}</th>
                <th>{t.table.bearingCalc}</th>
                <th>{names.distance}</th>
                <th>{t.table.distanceCalc}</th>
                <th className="left">{names.neighbour}</th>
              </tr>
            </thead>
            <tbody ref={body} title={editing ? undefined : t.table.editHint}>
              {vertices.map((v, i) => {
                const [leg, calc, point, ll] = [legs[i]!, analysis.legs[i], analysis.layout.points[i], analysis.layout.lonLat[i]]
                const show = (field: 'a' | 'b') => {
                  if (v[field]) return cell(v.id, field, formatValue(v[field], field, crs, t.locale), { value: v[field] })
                  const n = parcel.mode === 'unanchored' || !point ? null : geographic ? (field === 'a' ? ll?.lon : ll?.lat) : field === 'a' ? point.x : point.y
                  return cell(v.id, field, n == null ? '' : formatCoordinate(n, crs, step, t.locale), { derived: n != null })
                }
                const mark = marks.vertex.get(v.id)
                return (
                  <tr key={v.id} data-row={v.id} className={[mark, v.id === selected && 'active'].filter(Boolean).join(' ')} aria-selected={v.id === selected}>
                    {cell(v.id, 'label', v.label)}
                    {show('a')}
                    {show('b')}
                    {hasAltitude && cell(v.id, 'altitude', v.altitude ? formatValue(v.altitude, 'altitude', crs, t.locale) : '', { value: v.altitude })}
                    {cell(v.id, 'bearing', leg.bearing ? editText(state, reading, 'bearing', leg.bearing) : '', { value: leg.bearing })}
                    <td className={calc?.bearingOk === false ? 'calc wrong' : 'calc'}>{calc?.bearing == null ? '' : formatAzimuth(calc.bearing, leg.bearing?.step || undefined)}</td>
                    {cell(v.id, 'distance', leg.distance ? formatValue(leg.distance, 'distance', crs, t.locale) : '', { value: leg.distance })}
                    <td className={calc?.distanceOk === false ? 'calc wrong' : 'calc'}>{calc?.distance == null ? '' : formatNumber(calc.distance, 2, t.locale)}</td>
                    {cell(v.id, 'neighbour', leg.neighbour ?? '')}
                  </tr>
                )
              })}
            </tbody>
          </table>
        </div>
      )}
    </section>
  )
}
