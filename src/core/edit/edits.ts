import { z } from 'zod'
import type { Leg, Parcel, RawReading, Value, Vertex } from '../model/types.ts'
import { modeOf } from '../model/values.ts'
import { parseArea } from '../parse/area.ts'
import { documentMark, interpret, readers, type InterpretOptions } from '../parse/interpret.ts'

const optionsSchema = z.object({
  datum: z.enum(['SIRGAS2000', 'WGS84', 'SAD69', 'UNSUPPORTED', 'UNKNOWN']).optional(),
  zone: z.number().int().min(18).max(25).optional(),
  hemisphere: z.enum(['N', 'S']).optional(),
  decimal: z.enum(['comma', 'dot']).optional(),
  alqueireHa: z.number().positive().max(20).optional(),
  rotationDeg: z.number().min(-360).max(360).optional(),
  bearingKind: z.enum(['plane', 'geodetic', 'magnetic', 'unknown']).optional(),
  areaMethod: z.enum(['local', 'utm', 'unknown']).optional(),
})

const id = z.string().regex(/^[vn]\d{1,6}$/)
const text = z.string().max(200)
export const EDITABLE = ['label', 'a', 'b', 'altitude', 'bearing', 'distance', 'neighbour'] as const

export const editSchema = z.discriminatedUnion('type', [
  z.object({ type: z.literal('options'), patch: optionsSchema }),
  z.object({ type: z.literal('field'), vertexId: id, field: z.enum(EDITABLE), text }),
  z.object({ type: z.literal('stated'), field: z.enum(['area', 'perimeter']), text }),
  z.object({ type: z.literal('confirm'), vertexId: id }),
  z.object({ type: z.literal('dismiss'), key: z.string().max(300) }),
  z.object({ type: z.literal('add'), id, afterId: id.nullable() }),
  z.object({ type: z.literal('delete'), vertexId: id }),
  z.object({ type: z.literal('move'), vertexId: id, by: z.union([z.literal(1), z.literal(-1)]) }),
])
export type Edit = z.infer<typeof editSchema>
export type EditableField = (typeof EDITABLE)[number]

export type DocumentState = { parcel: Parcel; options: InterpretOptions; dismissed: string[] }

const blankLeg = (from: string, to: string, like?: Leg): Leg => ({
  from,
  to,
  bearing: null,
  distance: null,
  neighbour: like?.neighbour ?? null,
  follows: like?.follows ?? 'unknown',
})

/** A leg survives only when it still joins the same two vertices. Anything else loses its measurements. */
function relink(vertices: Vertex[], before: Leg[]): Leg[] {
  return vertices.map((v, i) => {
    const to = vertices[(i + 1) % vertices.length]!.id
    const same = before.find((l) => l.from === v.id && l.to === to)
    return same ?? blankLeg(v.id, to, before.find((l) => l.from === v.id))
  })
}

export function readField(state: DocumentState, raw: RawReading, field: EditableField, input: string): { value: number; step: number } | null {
  const mark = documentMark(raw, state.options)
  if (field === 'bearing') return readers.bearing(state.options.rotationDeg)(input)
  if (state.parcel.crs.kind === 'geographic' && field === 'a') return readers.longitude(input)
  if (state.parcel.crs.kind === 'geographic' && field === 'b') return readers.latitude(input)
  return readers.metres(mark)(input)
}

/** Applies one edit. Text that is not a number leaves the parcel as it was. */
function applyEdit(state: DocumentState, edit: Edit, raw: RawReading): DocumentState {
  const { parcel } = state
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
      const at = edit.afterId === null ? 0 : parcel.vertices.findIndex((v) => v.id === edit.afterId) + 1
      const vertices = parcel.vertices.toSpliced(at, 0, { id: edit.id, label: `N${edit.id.slice(1)}`, a: null, b: null, altitude: null })
      return withVertices(vertices, relink(vertices, parcel.legs))
    }
    case 'delete': {
      const vertices = parcel.vertices.filter((v) => v.id !== edit.vertexId)
      return vertices.length === parcel.vertices.length ? state : withVertices(vertices, relink(vertices, parcel.legs))
    }
    case 'move': {
      const i = parcel.vertices.findIndex((v) => v.id === edit.vertexId)
      const j = i + edit.by
      if (i < 0 || j < 0 || j >= parcel.vertices.length) return state
      const vertices = [...parcel.vertices]
      ;[vertices[i], vertices[j]] = [vertices[j]!, vertices[i]!]
      return withVertices(vertices, relink(vertices, parcel.legs))
    }
  }
}

/** The document after a list of edits. Undo is replaying a shorter list. */
export function replay(raw: RawReading, edits: Edit[]): DocumentState {
  const options: InterpretOptions = Object.assign({}, ...edits.map((e) => (e.type === 'options' ? e.patch : {})))
  const start: DocumentState = { parcel: interpret(raw, options), options, dismissed: [] }
  return edits.reduce((s, e) => applyEdit(s, e, raw), start)
}
