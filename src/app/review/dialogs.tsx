import { useMemo, useState } from 'react'
import { openCounts, type ExportInput } from '../../core/export/common.ts'
import { toCsv } from '../../core/export/csv.ts'
import { toGeoJson } from '../../core/export/geojson.ts'
import { toKml } from '../../core/export/kml.ts'
import { optionsPatch, type Edit } from '../../core/edit/edits.ts'
import { MAX_TEXT } from '../../core/model/schema.ts'
import type { AreaMethod, BearingKind, CoordinateOrder, Datum, Hemisphere, RawReading } from '../../core/model/types.ts'
import { interpret, type InterpretOptions } from '../../core/parse/interpret.ts'
import { readPoints } from '../../core/parse/points.ts'
import { useText } from '../i18n/index.ts'
import { useStore, type ExportFormat } from '../state/store.ts'
import { Modal } from '../ui/Modal.tsx'
import { fileNameOf, saveFile } from '../ui/save-file.ts'

const ZONES = [18, 19, 20, 21, 22, 23, 24, 25].flatMap((zone): [number, Hemisphere][] => (zone <= 22 ? [[zone, 'N'], [zone, 'S']] : [[zone, 'S']]))
const DATUMS: [Datum, string][] = [['SIRGAS2000', 'SIRGAS 2000'], ['WGS84', 'WGS 84'], ['SAD69', 'SAD 69']]

function ZoneSelect({ value, onChange, empty }: { value: string; onChange(v: string): void; empty: string }) {
  const t = useText()
  return (
    <label>
      {t.settings.zone}
      <select value={value} onChange={(e) => onChange(e.target.value)}>
        <option value="">{empty}</option>
        {ZONES.map(([z, h]) => (
          <option key={`${z}${h}`} value={`${z}${h}`}>
            {h === 'N' ? t.settings.north(z) : t.settings.south(z)}
          </option>
        ))}
      </select>
    </label>
  )
}
const zoneOption = (v: string): Pick<InterpretOptions, 'zone' | 'hemisphere'> => (v ? { zone: Number(v.slice(0, 2)), hemisphere: v.slice(2) as Hemisphere } : {})

export function PasteDialog({ onClose }: { onClose(): void }) {
  const t = useText()
  const { usePoints: open } = useStore()
  const [text, setText] = useState('')
  const [datum, setDatum] = useState<Datum>('SIRGAS2000')
  const [zone, setZone] = useState('')
  const [order, setOrder] = useState<CoordinateOrder | null>(null)
  const { needsOrder } = useMemo(() => readPoints(text), [text])
  const { count, skipped, reading } = useMemo(() => readPoints(text, needsOrder ? order : null), [text, needsOrder, order])
  const geographic = count > 0 && interpret(reading).crs.kind === 'geographic'
  return (
    <Modal title={t.paste.title} onClose={onClose} wide>
      <form
        onSubmit={(e) => {
          e.preventDefault()
          open(reading, { datum, ...zoneOption(geographic ? '' : zone) }, t.paste.name)
        }}
      >
        <p>{t.paste.hint}</p>
        <textarea autoFocus rows={11} spellCheck={false} value={text} aria-label={t.paste.title} placeholder={'P-01; 412.318,42; 7.642.905,16\nP-02; 412.742,87; 7.643.021,55'} onChange={(e) => setText(e.target.value)} />
        {skipped.length > 0 && (
          <p className="error-text">
            {t.paste.skipped(skipped.length)} {skipped.slice(0, 3).join(' / ')}
          </p>
        )}
        <div className="fields">
          <label>
            {t.paste.datum}
            <select value={datum} onChange={(e) => setDatum(e.target.value as Datum)}>
              {DATUMS.map(([id, name]) => <option key={id} value={id}>{name}</option>)}
            </select>
          </label>
          {!geographic && <ZoneSelect value={zone} onChange={setZone} empty={t.settings.alqueireAsk} />}
          {needsOrder && (
            <label>
              {t.paste.order}
              <select value={order ?? ''} onChange={(e) => setOrder((e.target.value || null) as CoordinateOrder | null)}>
                <option value="">{t.settings.alqueireAsk}</option>
                <option value="EN">E, N</option>
                <option value="NE">N, E</option>
              </select>
              <small>{t.paste.orderHint}</small>
            </label>
          )}
        </div>
        <footer>
          <button type="button" className="secondary" onClick={onClose}>{t.common.cancel}</button>
          <button type="submit" className="primary" disabled={count === 0 || (needsOrder && !order)}>{t.paste.use(count)}</button>
        </footer>
      </form>
    </Modal>
  )
}

export function SettingsDialog({ onClose }: { onClose(): void }) {
  const t = useText()
  const { work, edit } = useStore()
  const { options, parcel } = work!.state
  const first = parcel.vertices[0]
  const [draft, setDraft] = useState<InterpretOptions>(options)
  const [rotation, setRotation] = useState(options.rotationDeg ? String(options.rotationDeg) : '')
  const [start, setStart] = useState({ a: '', b: '' })
  const needsStart = parcel.mode === 'unanchored' && first !== undefined
  const reading: RawReading = work!.reading
  const alqueire = /alq/i.test(reading.area?.text ?? '')
  const zone = draft.zone ? `${draft.zone}${draft.hemisphere ?? 'S'}` : ''
  const turned = Number(rotation.replace(',', '.') || 0)
  const pick = <T extends string>(key: keyof InterpretOptions, label: string, choices: [T, string][]) => (
    <label>
      {label}
      <select value={(draft[key] as string | undefined) ?? ''} onChange={(e) => setDraft({ ...draft, [key]: e.target.value || undefined })}>
        <option value="">{t.settings.auto}</option>
        {choices.map(([id, name]) => <option key={id} value={id}>{name}</option>)}
      </select>
    </label>
  )
  return (
    <Modal title={t.settings.title} onClose={onClose} wide>
      <form
        onSubmit={(e) => {
          e.preventDefault()
          const edits: Edit[] = [{ type: 'options', patch: optionsPatch({ ...draft, rotationDeg: turned || undefined }) }]
          if (needsStart && start.a.trim() && start.b.trim()) {
            edits.push({ type: 'field', vertexId: first.id, field: 'a', text: start.a }, { type: 'field', vertexId: first.id, field: 'b', text: start.b })
          }
          edit(...edits)
          onClose()
        }}
      >
        <div className="fields">
          {pick<Datum>('datum', t.settings.datum, DATUMS)}
          {parcel.crs.kind === 'utm' && <ZoneSelect value={zone} empty={t.settings.auto} onChange={(v) => setDraft({ ...draft, zone: undefined, hemisphere: undefined, ...zoneOption(v) })} />}
          {pick('decimal', t.settings.decimal, [['comma', t.settings.comma], ['dot', t.settings.dot]])}
          {pick<AreaMethod>('areaMethod', t.settings.areaMethod, [['local', t.settings.local], ['utm', t.settings.utm]])}
          {pick<BearingKind>('bearingKind', t.settings.bearings, [['plane', t.settings.plane], ['geodetic', t.settings.geodetic], ['magnetic', t.settings.magnetic]])}
          <label>
            {t.settings.rotation}
            <input inputMode="decimal" value={rotation} aria-invalid={!Number.isFinite(turned)} onChange={(e) => setRotation(e.target.value)} />
            <small>{t.settings.rotationHint}</small>
          </label>
          {alqueire && (
            <label>
              {t.settings.alqueire}
              <select value={draft.alqueireHa ?? ''} onChange={(e) => setDraft({ ...draft, alqueireHa: Number(e.target.value) || undefined })}>
                <option value="">{t.settings.alqueireAsk}</option>
                {t.settings.alqueires.map(([ha, name]) => <option key={ha} value={ha}>{name}</option>)}
              </select>
            </label>
          )}
        </div>
        {needsStart && (
          <fieldset>
            <legend>{t.settings.start}</legend>
            <div className="fields">
              <label>
                {t.table.e}
                <input inputMode="decimal" maxLength={MAX_TEXT} value={start.a} onChange={(e) => setStart({ ...start, a: e.target.value })} />
              </label>
              <label>
                {t.table.n}
                <input inputMode="decimal" maxLength={MAX_TEXT} value={start.b} onChange={(e) => setStart({ ...start, b: e.target.value })} />
              </label>
            </div>
            <small>{t.settings.startHint}</small>
          </fieldset>
        )}
        <footer>
          <button type="button" className="secondary" onClick={onClose}>{t.common.cancel}</button>
          <button type="submit" className="primary" disabled={!Number.isFinite(turned) || Math.abs(turned) > 360}>{t.common.save}</button>
        </footer>
      </form>
    </Modal>
  )
}

const FILE: Record<ExportFormat, { extension: string; type: string; write(i: ExportInput): string | null; records: boolean }> = {
  kml: { extension: 'kml', type: 'application/vnd.google-earth.kml+xml', write: toKml, records: true },
  geojson: { extension: 'geojson', type: 'application/geo+json', write: toGeoJson, records: true },
  csv: { extension: 'csv', type: 'text/csv', write: (i) => toCsv(i, 'full'), records: true },
  'csv-ne': { extension: 'csv', type: 'text/csv', write: (i) => toCsv(i, 'ne'), records: false },
  'csv-lonlat': { extension: 'csv', type: 'text/csv', write: (i) => toCsv(i, 'nome-long-lat'), records: false },
  'csv-local': { extension: 'csv', type: 'text/csv', write: (i) => toCsv(i, 'local'), records: false },
}

export function ExportDialog({ onClose }: { onClose(): void }) {
  const t = useText()
  const { work, exportFormat } = useStore()
  const [names, setNames] = useState(false)
  const [now] = useState(() => new Date())
  const { parcel } = work!.state
  const input: ExportInput = { parcel, analysis: work!.analysis, options: { title: work!.title, includeNeighbours: names, now } }
  const files = Object.fromEntries(Object.entries(FILE).map(([id, f]) => [id, f.write(input)])) as Record<ExportFormat, string | null>
  const available = (Object.keys(FILE) as ExportFormat[]).filter((f) => files[f] !== null)
  const [wanted, setWanted] = useState<ExportFormat>(exportFormat)
  const format = files[wanted] === null ? available[0] : wanted
  const { errors } = openCounts(work!.analysis)
  const hasNames = parcel.legs.some((l) => l.neighbour)
  const carriesNames = format === 'kml' || format === 'geojson' || format === 'csv'
  const labels: Record<ExportFormat, string> = { kml: t.export.kml, geojson: t.export.geojson, csv: t.export.csv, 'csv-ne': t.export.csvNe, 'csv-lonlat': t.export.csvLonLat, 'csv-local': t.export.csvLocal }
  return (
    <Modal title={t.export.title} onClose={onClose}>
      <form
        onSubmit={(e) => {
          e.preventDefault()
          if (!format) return
          const f = FILE[format]
          saveFile(`${fileNameOf(work!.title)}.${f.extension}`, `${f.type};charset=utf-8`, files[format]!)
          onClose()
        }}
      >
        <fieldset className="choices">
          <legend className="sr">{t.export.format}</legend>
          {(Object.keys(FILE) as ExportFormat[]).map((f) => (
            <label key={f} className={files[f] === null ? 'off' : ''}>
              <input type="radio" name="format" checked={f === format} disabled={files[f] === null} onChange={() => setWanted(f)} />
              {labels[f]}
            </label>
          ))}
        </fieldset>
        {parcel.mode === 'unanchored' ? <p>{t.export.unavailable}</p> : files.kml === null && <p>{t.export.incomplete}</p>}
        {hasNames && carriesNames && (
          <label className="check">
            <input type="checkbox" checked={names} onChange={(e) => setNames(e.target.checked)} />
            <span>
              {t.export.neighbours} <small>{t.export.neighboursHint}</small>
            </span>
          </label>
        )}
        {errors > 0 && format && (
          <p className="warning" role="alert">
            <strong>{t.export.open(errors)}</strong> {t.export.openHint(FILE[format].records)}
          </p>
        )}
        <small>{t.export.disclaimer}</small>
        <footer>
          <button type="button" className="secondary" onClick={onClose}>{t.common.cancel}</button>
          <button type="submit" className="primary" disabled={!format}>{errors > 0 ? t.export.confirm : t.export.go}</button>
        </footer>
      </form>
    </Modal>
  )
}

export function LeaveDialog({ onClose }: { onClose(): void }) {
  const t = useText()
  const { home } = useStore()
  return (
    <Modal title={t.leave.title} onClose={onClose}>
      <p>{t.leave.text}</p>
      <footer>
        <button type="button" className="secondary" onClick={onClose}>{t.common.cancel}</button>
        <button type="button" className="primary" onClick={home}>{t.leave.go}</button>
      </footer>
    </Modal>
  )
}

export function SatelliteDialog({ onClose }: { onClose(): void }) {
  const t = useText()
  const { allowSatellite } = useStore()
  return (
    <Modal title={t.map.noticeTitle} onClose={onClose}>
      <p>{t.map.notice}</p>
      <footer>
        <button type="button" className="secondary" onClick={onClose}>{t.common.cancel}</button>
        <button type="button" className="primary" onClick={allowSatellite}>{t.map.turnOn}</button>
      </footer>
    </Modal>
  )
}
