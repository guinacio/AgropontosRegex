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
import { openFile, openPdf, OpenError, type DocumentSource, type Turns } from '../document/source.ts'
import { readSample, SAMPLE_TITLES, type SampleId } from './samples.ts'

export type Provenance = 'sample' | 'model' | 'pasted' | 'project'
export type Dialog = 'paste' | 'settings' | 'export' | 'satellite' | 'leave' | null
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
  /** How each page was turned when it was read. The marked places belong to that position. */
  turns: Record<number, Turns>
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
  /** True after the user agreed to ask the tile service about this plot. */
  satelliteAllowed: boolean
  /** The work as it was last written to a file. */
  saved: Pick<Work, 'reading' | 'edits' | 'cursor'> | null

  loadStatus(): Promise<void>
  /** Asks first when something would be lost. */
  leave(): void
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
  allowSatellite(): void
  setSatellite(on: boolean): void
  dismissFailure(): void
  projectFile(): string | null
}

type Core = Pick<Work, 'title' | 'provenance' | 'reading' | 'edits' | 'cursor' | 'textLayer' | 'turns'>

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

const setupsFor = (source: DocumentSource, turns: Record<number, Turns> = {}): PageSetup[] =>
  Array.from({ length: source.pageCount }, (_, i) => ({ page: i + 1, send: i < 10, turns: turns[i + 1] ?? 0, masks: [] }))

/** A sample nobody edited can be opened again at any time. Anything else would be gone. */
export const isUnsaved = ({ work, saved }: Pick<Store, 'work' | 'saved'>): boolean =>
  work !== null && !(work.provenance === 'sample' && work.cursor === 0) && !(saved?.reading === work.reading && saved.edits === work.edits && saved.cursor === work.cursor)

/** Another plot means another location, so the question is asked again. */
const NO_SATELLITE = { satellite: false, satelliteAllowed: false }
const baseName = (name: string) => name.replace(/\.[^.]+$/, '')

let reading: AbortController | null = null
/** Guards against a slow file finishing after the user opened another one. */
let ticket = 0

export const useStore = create<Store>()((set, get) => {
  const replaceSource = (source: DocumentSource | null, turns: Record<number, Turns> = {}) => {
    const old = get().source
    if (old && old !== source) old.close()
    return { source, setups: source ? setupsFor(source, turns) : [], page: 1 }
  }
  const change = (next: (w: Work) => Core) => {
    const { work, selected } = get()
    if (!work) return
    const changed = compute(next(work))
    const kept = changed.state.parcel.vertices.some((v) => v.id === selected)
    set({ work: changed, selected: kept ? selected : null })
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
    ...NO_SATELLITE,
    saved: null,

    async loadStatus() {
      if (!__DEMO__) set({ status: await fetchStatus() })
    },
    leave: () => (isUnsaved(get()) && !__DEMO__ ? set({ dialog: 'leave' }) : get().home()),
    home() {
      ticket++
      reading?.abort()
      set({ ...replaceSource(null), screen: 'start', work: null, saved: null, selected: null, failure: null, busy: null, dialog: null, ...NO_SATELLITE })
    },
    openSample: (id) =>
      open(async (isCurrent) => {
        const { pdf, reading: raw } = await readSample(id)
        const source = await openPdf(pdf)
        const textLayer = await textOf(source, setupsFor(source).map((s) => s.page))
        if (!isCurrent()) return source.close()
        const work = start({ title: SAMPLE_TITLES[id], provenance: 'sample', reading: raw, textLayer, turns: {} })
        set({ ...replaceSource(source), work, saved: null, fileName: id, selected: firstProblem(work), screen: 'work', ...NO_SATELLITE })
      }),
    openDocument: (file) =>
      open(async (isCurrent) => {
        const source = await openFile(file)
        if (!isCurrent()) return source.close()
        set({ ...replaceSource(source), fileName: baseName(file.name), work: null, selected: null, screen: 'prepare', ...NO_SATELLITE })
        void get().loadStatus()
      }),
    attachDocument: (file) =>
      open(async (isCurrent) => {
        const source = await openFile(file)
        const textLayer = await textOf(source, setupsFor(source).map((s) => s.page))
        if (!isCurrent()) return source.close()
        set(replaceSource(source, get().work?.turns))
        change((w) => ({ ...w, textLayer }))
      }),
    openProjectFile: (file) =>
      open(async (isCurrent) => {
        const result = openProject(await file.text())
        if (!isCurrent()) return
        if (!result.ok) return set({ failure: { code: result.reason } })
        const { title, reading: raw, edits, turns = {} } = result.project
        const work = start({ title, provenance: 'project', reading: raw, textLayer: {}, turns }, edits)
        set({ ...replaceSource(null), work, saved: work, fileName: baseName(file.name), selected: firstProblem(work), screen: 'work', ...NO_SATELLITE })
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
        const work = start({ title: fileName, provenance: 'model', reading: raw, textLayer, turns: Object.fromEntries(chosen.map((s) => [s.page, s.turns])) })
        set({ work, selected: firstProblem(work), page: chosen[0]!.page, screen: 'work' })
      } catch (e) {
        if (mine === ticket) set({ failure: failureOf(e) })
      } finally {
        if (mine === ticket) set({ busy: null })
      }
    },
    cancelReading: () => reading?.abort(),
    usePoints(raw, options, title) {
      const { source, setups, fileName } = get()
      const work = start({ title: source ? fileName : title, provenance: 'pasted', reading: raw, textLayer: {}, turns: Object.fromEntries(setups.map((s) => [s.page, s.turns])) }, Object.keys(options).length ? [{ type: 'options', patch: options }] : [])
      set({ work, screen: 'work', dialog: null, selected: null, ...NO_SATELLITE, failure: null })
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
    allowSatellite: () => set({ satellite: true, satelliteAllowed: true, dialog: null }),
    setSatellite: (on) => set({ satellite: on, dialog: null }),
    dismissFailure: () => set({ failure: null }),
    projectFile() {
      const w = get().work
      if (!w) return null
      set({ saved: w })
      return saveProject({ title: w.title, reading: w.reading, edits: w.edits.slice(0, w.cursor), turns: w.turns })
    },
  }
})
