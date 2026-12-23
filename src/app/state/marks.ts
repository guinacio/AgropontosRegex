import type { Suggestion } from '../../core/model/types.ts'
import type { Work } from './store.ts'

export type Mark = 'error' | 'attention'
export type Marks = {
  vertex: Map<string, Mark>
  /** Keyed by "vertexId:field". */
  cell: Map<string, Mark>
  suggestions: (Suggestion & { offsetM: number })[]
}

/** Which rows, cells, corners and highlights carry a mark. Every panel reads the same answer. */
export function marksOf({ analysis, state }: Work): Marks {
  const marks: Marks = { vertex: new Map(), cell: new Map(), suggestions: [] }
  const put = (map: Map<string, Mark>, key: string, mark: Mark) => {
    if (map.get(key) !== 'error') map.set(key, mark)
  }
  for (const f of analysis.findings) {
    if (f.level !== 'error' && f.level !== 'attention') continue
    const isDetail = f.vertexIds.length === 1
    if (f.suggestion) {
      marks.suggestions.push({ ...f.suggestion, offsetM: Number(f.values.offsetM) })
      put(marks.cell, `${f.suggestion.vertexId}:${f.suggestion.field}`, 'error')
    }
    if (isDetail && f.check !== 'closure') put(marks.vertex, f.vertexIds[0]!, f.level)
    if (isDetail && typeof f.values.field === 'string') put(marks.cell, `${f.vertexIds[0]}:${f.values.field}`, f.level)
  }
  for (const id of marks.vertex.keys()) if (!state.parcel.vertices.some((v) => v.id === id)) marks.vertex.delete(id)
  return marks
}
