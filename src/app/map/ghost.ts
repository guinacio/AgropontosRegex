import { fieldReader, withField } from '../../core/checks/suggest.ts'
import { layout } from '../../core/geo/layout.ts'
import type { XY } from '../../core/geo/plane.ts'
import type { Suggestion } from '../../core/model/types.ts'
import { documentMark } from '../../core/parse/interpret.ts'
import type { Work } from '../state/store.ts'

/** Where a vertex would be if its suggestion were accepted. */
export function ghostOf(work: Work, s: Suggestion): XY | null {
  const { parcel, options } = work.state
  const i = parcel.vertices.findIndex((v) => v.id === s.vertexId)
  const old = parcel.vertices[i]?.[s.field]
  const read = fieldReader(parcel, s.field, documentMark(work.reading, options))(s.text)
  return old && read ? (layout(withField(parcel, s.vertexId, s.field, { ...old, ...read })).points[i] ?? null) : null
}
