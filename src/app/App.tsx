import { useEffect, useMemo } from 'react'
import { DocumentPanel } from './document/DocumentPanel.tsx'
import { PrepareScreen } from './document/PrepareScreen.tsx'
import { useText, useToggleLanguage } from './i18n/index.ts'
import { MapPanel } from './map/MapPanel.tsx'
import { ChecksPanel } from './review/ChecksPanel.tsx'
import { CorrectionCard } from './review/CorrectionCard.tsx'
import { ExportDialog, LeaveDialog, PasteDialog, SatelliteDialog, SettingsDialog } from './review/dialogs.tsx'
import { StartScreen } from './start/StartScreen.tsx'
import { marksOf } from './state/marks.ts'
import { isUnsaved, useStore } from './state/store.ts'
import { PointsTable } from './table/PointsTable.tsx'
import { Close, Download, Logo, Redo, Undo } from './ui/icons.tsx'
import { fileNameOf, saveFile } from './ui/save-file.ts'

function Header() {
  const t = useText()
  const toggle = useToggleLanguage()
  const { screen, work, leave, undo, redo, showDialog, projectFile, fileName } = useStore()
  const empty = !work?.state.parcel.vertices.length
  return (
    <header className="top">
      <button type="button" className="logo" onClick={leave} aria-label={`AgroPontos. ${t.header.home}`}>
        <Logo /> AgroPontos
      </button>
      <div className="title">{screen === 'work' ? work?.title : screen === 'prepare' ? fileName : ''}</div>
      {screen === 'work' && work && (
        <>
          <button type="button" className="icon" aria-label={t.header.undo} title={`${t.header.undo} (Ctrl+Z)`} disabled={work.cursor === 0} onClick={undo}>
            <Undo />
          </button>
          <button type="button" className="icon" aria-label={t.header.redo} title={`${t.header.redo} (Ctrl+Y)`} disabled={work.cursor === work.edits.length} onClick={redo}>
            <Redo />
          </button>
          {!__DEMO__ && (
            <button type="button" className="secondary extra" onClick={() => saveFile(`${fileNameOf(work.title)}.agropontos.json`, 'application/json', projectFile()!)}>
              {t.header.project}
            </button>
          )}
          <button type="button" className="secondary extra" disabled={empty} onClick={() => showDialog('export', 'csv')}>
            {t.header.csv}
          </button>
          <button type="button" className="primary" disabled={empty} onClick={() => showDialog('export', 'kml')}>
            <Download /> {t.header.kml}
          </button>
        </>
      )}
      <button type="button" className="quiet" onClick={toggle} lang={t.locale === 'pt-BR' ? 'en' : 'pt-BR'}>
        {t.header.language}
      </button>
    </header>
  )
}

function Failure() {
  const t = useText()
  const { failure, dismissFailure } = useStore()
  if (!failure) return null
  return (
    <div className="failure" role="alert">
      <span>
        {failure.page !== undefined && t.common.onPage(failure.page)}
        {t.errors[failure.code] ?? t.errors.api}
      </span>
      <button type="button" className="icon" aria-label={t.common.close} onClick={dismissFailure}>
        <Close />
      </button>
    </div>
  )
}

function Workbench() {
  const t = useText()
  const { work, selected } = useStore()
  const marks = useMemo(() => work && marksOf(work), [work])
  if (!work || !marks) return null
  // One question at a time: the selected vertex when it has one, otherwise the first.
  const suggestion = marks.suggestions.find((s) => s.vertexId === selected) ?? marks.suggestions[0]
  return (
    <main className="work">
      <DocumentPanel card={suggestion ? <CorrectionCard key={`${suggestion.vertexId}${suggestion.text}`} suggestion={suggestion} /> : null} cardVertex={suggestion?.vertexId ?? null} />
      <div className="right">
        <MapPanel />
        <ChecksPanel />
        <PointsTable />
      </div>
      <footer className="origin" data-provenance={work.provenance}>{t.provenance[work.provenance]}</footer>
    </main>
  )
}

export function App() {
  const { screen, dialog, showDialog, work, undo, redo, loadStatus } = useStore()
  const close = () => showDialog(null)

  useEffect(() => void loadStatus(), [loadStatus])
  useEffect(() => {
    const keys = (e: KeyboardEvent) => {
      if (!(e.ctrlKey || e.metaKey) || e.target instanceof HTMLInputElement || e.target instanceof HTMLTextAreaElement) return
      const key = e.key.toLowerCase()
      if (key === 'z' && !e.shiftKey) undo()
      else if (key === 'y' || (key === 'z' && e.shiftKey)) redo()
      else return
      e.preventDefault()
    }
    window.addEventListener('keydown', keys)
    return () => window.removeEventListener('keydown', keys)
  }, [undo, redo])
  // The work lives only in this page until it is saved, so closing it asks first.
  const unsaved = useStore(isUnsaved) && !__DEMO__
  useEffect(() => {
    if (!unsaved) return
    const ask = (e: BeforeUnloadEvent) => e.preventDefault()
    window.addEventListener('beforeunload', ask)
    return () => window.removeEventListener('beforeunload', ask)
  }, [unsaved])

  return (
    <>
      <Header />
      <Failure />
      {screen === 'start' ? <StartScreen /> : screen === 'prepare' ? <PrepareScreen /> : <Workbench />}
      {dialog === 'paste' && <PasteDialog onClose={close} />}
      {dialog === 'settings' && work && <SettingsDialog onClose={close} />}
      {dialog === 'export' && work && <ExportDialog onClose={close} />}
      {dialog === 'leave' && <LeaveDialog onClose={close} />}
      {dialog === 'satellite' && <SatelliteDialog onClose={close} />}
    </>
  )
}
