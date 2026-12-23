import type { Recording } from '../../core/model/schema.ts'
import { parseRecording, recordedReader } from '../../reader/recorded/index.ts'
import type { RawReading } from '../../core/model/types.ts'

const pdfs = import.meta.glob<string>('/fixtures/*/document.pdf', { query: '?url', import: 'default' })
const readings = import.meta.glob<unknown>('/fixtures/*/reading.json', { import: 'default' })

export const SAMPLE_IDS = ['utm-misread', 'utm-prose', 'sigef-table', 'two-pages', 'sad69-traverse', 'rumos-1978', 'not-a-matricula'] as const
export type SampleId = (typeof SAMPLE_IDS)[number]

export const SAMPLE_TITLES: Record<SampleId, string> = {
  'utm-misread': 'Matrícula 12.408, Fazenda Santa Aurélia, Vale do Ipê, MG',
  'utm-prose': 'Matrícula 12.408, Fazenda Santa Aurélia, Vale do Ipê, MG',
  'sigef-table': 'Matrícula 5.561, Fazenda Lagoa Funda, Serra Clara, TO',
  'two-pages': 'Matrícula 21.730, Sítio Água Clara, Pinhal Alto, PR',
  'sad69-traverse': 'Gleba Castanheira, Rio Manso do Norte, PA',
  'rumos-1978': 'Matrícula 318, Sítio Cachoeirinha, Vila Nova, SP',
  'not-a-matricula': 'Ata de reunião',
}

const raw = (id: SampleId) => readings[`/fixtures/${id}/reading.json`]!()
export const sampleRecording = async (id: SampleId): Promise<Recording> => parseRecording(await raw(id))

/** Same interface as a live reading, so the demo and the app follow one path. */
export async function readSample(id: SampleId): Promise<{ pdf: Uint8Array; reading: RawReading }> {
  const url = await pdfs[`/fixtures/${id}/document.pdf`]!()
  const pdf = new Uint8Array(await (await fetch(url)).arrayBuffer())
  const reading = await recordedReader(() => raw(id)).read([], { signal: new AbortController().signal, onProgress: () => {} })
  return { pdf, reading }
}
