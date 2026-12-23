import { create } from 'zustand'
import { analyse, type Analysis } from '../../core/checks/index.ts'
import { suggestionKey } from '../../core/checks/context.ts'
import { replay, type DocumentState, type Edit } from '../../core/edit/edits.ts'
import { openProject, saveProject } from '../../core/export/project.ts'
import type { RawReading, Suggestion } from '../../core/model/types.ts'
import { documentMark, type InterpretOptions } from '../../core/parse/interpret.ts'
import { ReaderError } from '../../reader/index.ts'
import { fetchStatus, httpReader } from '../../reader/http/client.ts'
import type { Status } from '../../reader/http/protocol.ts'
import { pageImage, type Mask, type PageSetup } from '../document/prepare-page.ts'
import { openFile, openPdf, OpenError, type DocumentSource } from '../document/source.ts'
import { readSample, SAMPLE_TITLES, type SampleId } from './samples.ts'

export type Provenance = 'sample' | 'model' | 'pasted' | 'project'
export type Dialog = 'paste' | 'settings' | 'export' | 'satellite' | null
export type ExportFormat = 'kml' | 'geojson' | 'csv' | 'csv-ne' | 'csv-lonlat' | 'csv-local'
export type Failure = { code: string; page?: number }

/** An open reading, its edits, and everything calculated from them. */
export type Work = {
  title: string
  provenance: Provenance
  reading: RawReading
  edits: Edit[]
  /** How many edits are in effect. The rest can be redone. */
  cursor: number
  textLayer: Record<number, string>
  state: DocumentState
  analysis: Analysis
}

type Store = {
  screen: 'start' | 'prepare' | 'work'
  busy: { done: number; total: number } | 'opening' | null
  failure: Failure | null
  dialog: Dialog
  exportFormat: ExportFormat
  status: Status | null | undefined
  source: DocumentSource | null
  fileName: string
  setups: PageSetup[]
  page: number
  work: Work | null
  selected: string | null
  satellite: boolean

  loadStatus(): Promise<void>
  home(): void
  openSample(id: SampleId): Promise<void>
  openDocument(file: File): Promise<void>
  attachDocument(file: File): Promise<void>
  openProjectFile(file: File): Promise<void>
  setSetup(page: number, patch: Partial<Omit<PageSetup, 'page'>>): void
  addMask(page: number, mask: Mask): void
  sendPages(): Promise<void>
  cancelReading(): void
  usePoints(reading: RawReading, options: InterpretOptions, title: string): void
  edit(...edits: Edit[]): void
  undo(): void
  redo(): void
  accept(s: Suggestion): void
  refuse(s: Suggestion): void
  addVertex(afterId: string | null): void
  select(id: string | null): void
  goToPage(page: number): void
  showDialog(dialog: Dialog, format?: ExportFormat): void
  setSatellite(on: boolean): void
  dismissFailure(): void
  projectFile(): string | null
}

type Core = Pick<Work, 'title' | 'provenance' | 'reading' | 'edits' | 'cursor' | 'textLayer'>

function compute(w: Core): Work {
  const state = replay(w.reading, w.edits.slice(0, w.cursor))
  const { options, dismissed } = state
  const analysis = analyse(state.parcel, {
    meridianOrZone: w.reading.meridianOrZone,
    dismissed,
    textLayer: w.textLayer,
    mark: documentMark(w.reading, options),
    zoneConfirmed: options.zone !== undefined,
  })
  return { ...w, state, analysis }
}

const start = (core: Omit<Core, 'edits' | 'cursor'>, edits: Edit[] = []) => compute({ ...core, edits, cursor: edits.length })

/** The first vertex that needs attention is selected, so the page opens on it. */
const firstProblem = (w: Work) => w.analysis.findings.find((f) => f.suggestion)?.vertexIds[0] ?? null

const failureOf = (e: unknown): Failure =>
  e instanceof OpenError ? { code: e.reason } : e instanceof ReaderError ? { code: e.code, ...(e.page !== undefined && { page: e.page }) } : { code: 'damaged' }

async function textOf(source: DocumentSource, pages: number[]): Promise<Record<number, string>> {
  const entries = await Promise.all(pages.map(async (p) => [p, await source.text(p).catch(() => '')] as const))
  return Object.fromEntries(entries)
}

const setupsFor = (source: DocumentSource): PageSetup[] => Array.from({ length: source.pageCount }, (_, i) => ({ page: i + 1, send: i < 10, turns: 0, masks: [] }))
const baseName = (name: string) => name.replace(/\.[^.]+$/, '')

let reading: AbortController | null = null
/** Guards against a slow file finishing after the user opened another one. */
let ticket = 0

export const useStore = create<Store>()((set, get) => {
  const replaceSource = (source: DocumentSource | null) => {
    const old = get().source
    if (old && old !== source) old.close()
    return { source, setups: source ? setupsFor(source) : [], page: 1 }
  }
  const change = (next: (w: Work) => Core) => {
    const { work } = get()
    if (work) set({ work: compute(next(work)) })
  }
  const open = async (task: (isCurrent: () => boolean) => Promise<void>) => {
    const mine = ++ticket
    reading?.abort()
    set({ busy: 'opening', failure: null, dialog: null })
    try {
      await task(() => mine === ticket)
    } catch (e) {
      if (mine === ticket) set({ failure: failureOf(e) })
    } finally {
      if (mine === ticket) set({ busy: null })
    }
  }

  return {
    screen: 'start',
    busy: null,
    failure: null,
    dialog: null,
    exportFormat: 'kml',
    status: undefined,
    source: null,
    fileName: '',
    setups: [],
    page: 1,
    work: null,
    selected: null,
    satellite: false,

    async loadStatus() {
      if (!__DEMO__) set({ status: await fetchStatus() })
    },
    home() {
      ticket++
      reading?.abort()
      set({ ...replaceSource(null), screen: 'start', work: null, selected: null, failure: null, busy: null, dialog: null, satellite: false })
    },
    openSample: (id) =>
      open(async (isCurrent) => {
        const { pdf, reading: raw } = await readSample(id)
        const source = await openPdf(pdf)
        const textLayer = await textOf(source, setupsFor(source).map((s) => s.page))
        if (!isCurrent()) return source.close()
        const work = start({ title: SAMPLE_TITLES[id], provenance: 'sample', reading: raw, textLayer })
        set({ ...replaceSource(source), work, fileName: id, selected: firstProblem(work), screen: 'work', satellite: false })
      }),
    openDocument: (file) =>
      open(async (isCurrent) => {
        const source = await openFile(file)
        if (!isCurrent()) return source.close()
        set({ ...replaceSource(source), fileName: baseName(file.name), work: null, selected: null, screen: 'prepare', satellite: false })
        void get().loadStatus()
      }),
    attachDocument: (file) =>
      open(async (isCurrent) => {
        const source = await openFile(file)
        const textLayer = await textOf(source, setupsFor(source).map((s) => s.page))
        if (!isCurrent()) return source.close()
        set(replaceSource(source))
        change((w) => ({ ...w, textLayer }))
      }),
    openProjectFile: (file) =>
      open(async (isCurrent) => {
        const result = openProject(await file.text())
        if (!isCurrent()) return
        if (!result.ok) return set({ failure: { code: result.reason } })
        const { title, reading: raw, edits } = result.project
        const work = start({ title, provenance: 'project', reading: raw, textLayer: {} }, edits)
        set({ ...replaceSource(null), work, fileName: baseName(file.name), selected: firstProblem(work), screen: 'work', satellite: false })
      }),
    setSetup: (page, patch) => set({ setups: get().setups.map((s) => (s.page === page ? { ...s, ...patch } : s)) }),
    addMask: (page, mask) => set({ setups: get().setups.map((s) => (s.page === page ? { ...s, masks: [...s.masks, mask] } : s)) }),
    async sendPages() {
      const { source, setups, fileName } = get()
      const chosen = setups.filter((s) => s.send)
      if (!source || !chosen.length || get().busy) return
      const mine = ++ticket
      reading = new AbortController()
      const { signal } = reading
      set({ busy: { done: 0, total: chosen.length }, failure: null })
      try {
        const pages = []
        for (const s of chosen) pages.push(await pageImage(source, s))
        const raw = await httpReader().read(pages, { signal, onProgress: (done, total) => mine === ticket && set({ busy: { done, total } }) })
        // A turned page no longer lines up with the text layer's order, but its digits are the same.
        const textLayer = await textOf(source, chosen.map((s) => s.page))
        if (mine !== ticket) return
        const work = start({ title: fileName, provenance: 'model', reading: raw, textLayer })
        set({ work, selected: firstProblem(work), page: chosen[0]!.page, screen: 'work' })
      } catch (e) {
        if (mine === ticket) set({ failure: failureOf(e) })
      } finally {
        if (mine === ticket) set({ busy: null })
      }
    },
    cancelReading: () => reading?.abort(),
    usePoints(raw, options, title) {
      const { source, fileName } = get()
      const work = start({ title: source ? fileName : title, provenance: 'pasted', reading: raw, textLayer: {} }, Object.keys(options).length ? [{ type: 'options', patch: options }] : [])
      set({ work, screen: 'work', dialog: null, selected: null, satellite: false, failure: null })
    },
    edit: (...edits) => change((w) => ({ ...w, edits: [...w.edits.slice(0, w.cursor), ...edits], cursor: w.cursor + edits.length })),
    undo: () => change((w) => ({ ...w, cursor: Math.max(0, w.cursor - 1) })),
    redo: () => change((w) => ({ ...w, cursor: Math.min(w.edits.length, w.cursor + 1) })),
    accept: (s) => get().edit({ type: 'field', ...s }),
    refuse: (s) => get().edit({ type: 'dismiss', key: suggestionKey(s) }),
    addVertex(afterId) {
      const w = get().work
      if (!w) return
      const used = w.edits.flatMap((e) => (e.type === 'add' ? [Number(e.id.slice(1))] : []))
      const id = `n${Math.max(0, ...used) + 1}`
      get().edit({ type: 'add', id, afterId })
      set({ selected: id })
    },
    select(id) {
      const { work, page } = get()
      const index = id?.startsWith('v') ? Number(id.slice(1)) - 1 : -1
      const v = work?.reading.vertices[index]
      const leg = work?.reading.legs[index]
      const box = v?.second?.box ?? v?.first?.box ?? v?.label?.box ?? leg?.bearing?.box ?? leg?.distance?.box
      set({ selected: id, page: box?.page ?? page })
    },
    goToPage: (page) => set({ page: Math.min(get().source?.pageCount ?? 1, Math.max(1, page)) }),
    showDialog: (dialog, format) => set({ dialog, ...(format && { exportFormat: format }) }),
    setSatellite: (on) => set({ satellite: on, dialog: null }),
    dismissFailure: () => set({ failure: null }),
    projectFile() {
      const w = get().work
      return w && saveProject({ title: w.title, reading: w.reading, edits: w.edits.slice(0, w.cursor) })
    },
  }
})
