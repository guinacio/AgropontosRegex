import type { Printed, RawReading } from '../src/core/model/types.ts'

export type Score = { field: string; right: number; total: number; wrong: string[] }

const plain = (p: Printed | null | undefined) => (p?.text ?? '').replace(/[\s\u00a0]+/g, '').replace(/[’′]/g, "'").replace(/[”″]/g, '"')

/** Compares two readings value by value. Only an exact match counts. */
export function score(expected: RawReading, got: RawReading): Score[] {
  const out = new Map<string, Score>()
  const add = (field: string, where: string, a: Printed | null | undefined, b: Printed | null | undefined) => {
    if (!a && !b) return
    const s = out.get(field) ?? { field, right: 0, total: 0, wrong: [] }
    s.total++
    if (plain(a) === plain(b)) s.right++
    else s.wrong.push(`${where}: expected ${a?.text ?? 'nothing'}, got ${b?.text ?? 'nothing'}`)
    out.set(field, s)
  }
  const n = Math.max(expected.vertices.length, got.vertices.length)
  for (let i = 0; i < n; i++) {
    const [a, b, p, q] = [expected.vertices[i], got.vertices[i], expected.legs[i], got.legs[i]]
    for (const f of ['label', 'first', 'second', 'altitude'] as const) add(f, `vertex ${i + 1}`, a?.[f], b?.[f])
    for (const f of ['bearing', 'distance'] as const) add(f, `leg ${i + 1}`, p?.[f], q?.[f])
  }
  for (const f of ['datum', 'area', 'perimeter'] as const) add(f, 'document', expected[f], got[f])
  return [...out.values()]
}
