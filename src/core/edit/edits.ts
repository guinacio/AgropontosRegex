import { z } from 'zod'
import type { Leg, Parcel, RawReading, Value, Vertex } from '../model/types.ts'
import { formatValue } from '../model/format.ts'
import { MAX_TEXT } from '../model/schema.ts'
import { modeOf } from '../model/values.ts'
import { parseArea } from '../parse/area.ts'
import { documentMark, interpret, readers, type InterpretOptions } from '../parse/interpret.ts'

/** Null puts an option back to what the document says. JSON would drop `undefined`. */
const optionsSchema = z.object({
  datum: z.enum(['SIRGAS2000', 'WGS84', 'SAD69', 'UNSUPPORTED', 'UNKNOWN']).nullable().optional(),
  zone: z.number().int().min(18).max(25).nullable().optional(),
  hemisphere: z.enum(['N', 'S']).nullable().optional(),
  decimal: z.enum(['comma', 'dot']).nullable().optional(),
  alqueireHa: z.number().positive().max(20).nullable().optional(),
  rotationDeg: z.number().min(-360).max(360).nullable().optional(),
  bearingKind: z.enum(['plane', 'geodetic', 'magnetic', 'unknown']).nullable().optional(),
  areaMethod: z.enum(['local', 'utm', 'unknown']).nullable().optional(),
})

/** A patch that says something about every option, so clearing one survives being saved. */
export const optionsPatch = (options: InterpretOptions) =>
  Object.fromEntries(Object.keys(optionsSchema.shape).map((k) => [k, options[k as keyof InterpretOptions] ?? null])) as z.infer<typeof optionsSchema>

const id = z.string().regex(/^[vn]\d{1,6}$/)
/** The same limit a reading has, so anything read can also be edited. */
const text = z.string().max(MAX_TEXT)
export const EDITABLE = ['label', 'a', 'b', 'altitude', 'bearing', 'distance', 'neighbour'] as const

export const editSchema = z.discriminatedUnion('type', [
  z.object({ type: z.literal('options'), patch: optionsSchema }),
  z.object({ type: z.literal('field'), vertexId: id, field: z.enum(EDITABLE), text }),
  z.object({ type: z.literal('stated'), field: z.enum(['area', 'perimeter']), text }),
  z.object({ type: z.literal('confirm'), vertexId: id }),
  z.object({ type: z.literal('dismiss'), key: z.string().max(MAX_TEXT + 100) }),
  z.object({ type: z.literal('add'), id, afterId: id.nullable() }),
  z.object({ type: z.literal('delete'), vertexId: id }),
  z.object({ type: z.literal('move'), vertexId: id, by: z.union([z.literal(1), z.literal(-1)]) }),
])
export type Edit = z.infer<typeof editSchema>
export type EditableField = (typeof EDITABLE)[number]

export type DocumentState = {
  parcel: Parcel
  options: InterpretOptions
  dismissed: string[]
  /** Legs broken by a change of order. They come back if their two corners meet again. */
  parted: Leg[]
}

const blankLeg = (from: string, to: string, like?: Leg): Leg => ({
  from,
  to,
  bearing: null,
  distance: null,
  neighbour: like?.neighbour ?? null,
  follows: like?.follows ?? 'unknown',
})

/** A leg survives only when it still joins the same two vertices. Anything else loses its measurements. */
function relink(vertices: Vertex[], before: Leg[], parted: Leg[]): Pick<DocumentState, 'parted'> & { legs: Leg[] } {
  const joins = (l: Leg, m: Leg) => l.from === m.from && l.to === m.to
  const pool = [...before, ...parted.filter((l) => !before.some((m) => joins(l, m)))]
  const legs = vertices.map((v, i) => {
    const to = vertices[(i + 1) % vertices.length]!.id
    return pool.find((l) => l.from === v.id && l.to === to) ?? blankLeg(v.id, to, before.find((l) => l.from === v.id))
  })
  return { legs, parted: pool.filter((l) => !legs.some((m) => joins(l, m))) }
}

export function readField(state: DocumentState, raw: RawReading, field: EditableField, input: string): { value: number; step: number } | null {
  const mark = documentMark(raw, state.options)
  if (field === 'bearing') return readers.bearing(state.options.rotationDeg)(input)
  if (state.parcel.crs.kind === 'geographic' && field === 'a') return readers.longitude(input)
  if (state.parcel.crs.kind === 'geographic' && field === 'b') return readers.latitude(input)
  return readers.metres(mark)(input)
}

/** What the cell shows when it opens for editing. Reading it back gives the same number. */
export function editText(state: DocumentState, raw: RawReading, field: 'a' | 'b' | 'altitude' | 'bearing' | 'distance', v: Value): string {
  // The rotation is added when a bearing is read, so it is taken off here.
  const value = field === 'bearing' && v.value !== null ? { ...v, value: v.value - (state.options.rotationDeg ?? 0) } : v
  return formatValue(value, field, state.parcel.crs, documentMark(raw, state.options) === 'comma' ? 'pt-BR' : 'en-US')
}

/** Applies one edit. Text that is not a number leaves the parcel as it was. */
function applyEdit(state: DocumentState, edit: Edit, raw: RawReading): DocumentState {
  const { parcel } = state
  const reorder = (vertices: Vertex[]): DocumentState => {
    const { legs, parted } = relink(vertices, parcel.legs, state.parted)
    return { ...withVertices(vertices, legs), parted }
  }
  const withVertices = (vertices: Vertex[], legs: Leg[]): DocumentState => ({ ...state, parcel: { ...parcel, vertices, legs, mode: modeOf(vertices) } })
  switch (edit.type) {
    case 'options':
      return state
    case 'dismiss':
      return { ...state, dismissed: [...state.dismissed, edit.key] }
    case 'field': {
      const { vertexId, field } = edit
      if (field === 'label') return withVertices(parcel.vertices.map((v) => (v.id === vertexId ? { ...v, label: edit.text.trim() || v.label } : v)), parcel.legs)
      if (field === 'neighbour') return withVertices(parcel.vertices, parcel.legs.map((l) => (l.from === vertexId ? { ...l, neighbour: edit.text.trim() || null } : l)))
      const empty = edit.text.trim() === ''
      const read = empty ? null : readField(state, raw, field, edit.text)
      if (!empty && !read) return state
      const next = (old: Value | null): Value | null => (read ? { ...read, source: old?.source ?? null, edited: true } : null)
      if (field === 'bearing' || field === 'distance') return withVertices(parcel.vertices, parcel.legs.map((l) => (l.from === vertexId ? { ...l, [field]: next(l[field]) } : l)))
      return withVertices(parcel.vertices.map((v) => (v.id === vertexId ? { ...v, [field]: next(v[field]) } : v)), parcel.legs)
    }
    case 'stated': {
      const mark = documentMark(raw, state.options)
      if (edit.field === 'area') {
        const r = parseArea(edit.text, mark, state.options.alqueireHa)
        return r.ok ? { ...state, parcel: { ...parcel, statedAreaHa: { value: r.value, step: r.step, source: parcel.statedAreaHa?.source ?? null, edited: true } } } : state
      }
      const r = readers.metres(mark)(edit.text)
      return r ? { ...state, parcel: { ...parcel, statedPerimeterM: { ...r, source: parcel.statedPerimeterM?.source ?? null, edited: true } } } : state
    }
    case 'confirm': {
      const seen = (v: Value | null) => v && (v.value === null ? v : { ...v, edited: true })
      return withVertices(
        parcel.vertices.map((v) => (v.id === edit.vertexId ? { ...v, a: seen(v.a), b: seen(v.b), altitude: seen(v.altitude) } : v)),
        parcel.legs.map((l) => (l.from === edit.vertexId ? { ...l, bearing: seen(l.bearing), distance: seen(l.distance) } : l)),
      )
    }
    case 'add': {
      if (parcel.vertices.some((v) => v.id === edit.id)) return state
      const after = parcel.vertices.findIndex((v) => v.id === edit.afterId)
      const at = edit.afterId === null ? 0 : after < 0 ? parcel.vertices.length : after + 1
      const vertices = parcel.vertices.toSpliced(at, 0, { id: edit.id, label: `N${edit.id.slice(1)}`, a: null, b: null, altitude: null })
      return reorder(vertices)
    }
    case 'delete': {
      const vertices = parcel.vertices.filter((v) => v.id !== edit.vertexId)
      return vertices.length === parcel.vertices.length ? state : reorder(vertices)
    }
    case 'move': {
      const i = parcel.vertices.findIndex((v) => v.id === edit.vertexId)
      const j = i + edit.by
      if (i < 0 || j < 0 || j >= parcel.vertices.length) return state
      const vertices = [...parcel.vertices]
      ;[vertices[i], vertices[j]] = [vertices[j]!, vertices[i]!]
      return reorder(vertices)
    }
  }
}

/** The document after a list of edits. Undo is replaying a shorter list. */
export function replay(raw: RawReading, edits: Edit[]): DocumentState {
  const merged = Object.assign({}, ...edits.map((e) => (e.type === 'options' ? e.patch : {})))
  const options: InterpretOptions = Object.fromEntries(Object.entries(merged).filter(([, v]) => v != null))
  const start: DocumentState = { parcel: interpret(raw, options), options, dismissed: [], parted: [] }
  return edits.reduce((s, e) => applyEdit(s, e, raw), start)
}
