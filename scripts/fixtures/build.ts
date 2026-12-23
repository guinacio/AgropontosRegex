import { mkdir, writeFile } from 'node:fs/promises'
import { fileURLToPath } from 'node:url'
import { recordingSchema, type Recording } from '../../src/core/model/schema.ts'
import { allFixtures } from './documents.ts'
import { scanFixtures } from './scan.ts'

const root = fileURLToPath(new URL('../../fixtures/', import.meta.url))

for (const f of await scanFixtures(await allFixtures())) {
  const recording: Recording = recordingSchema.parse({
    provenance: { kind: 'hand-written', date: '2026-12-23', note: 'Written with the document by scripts/fixtures. No model has read this file.' },
    reading: f.reading,
  })
  await mkdir(root + f.id, { recursive: true })
  await writeFile(`${root}${f.id}/document.pdf`, f.pdf)
  await writeFile(`${root}${f.id}/reading.json`, JSON.stringify(recording, null, 1) + '\n')
  await writeFile(`${root}${f.id}/truth.json`, JSON.stringify(f.truth, null, 1) + '\n')
  console.log(`${f.id}: ${Math.round(f.pdf.length / 1024)} KB, ${f.reading.vertices.length} vertices`)
}
