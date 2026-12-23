import { lazy, Suspense, useState } from 'react'
import { useText } from '../i18n/index.ts'
import { useStore } from '../state/store.ts'
import { Drawing } from './Drawing.tsx'

const SatelliteMap = lazy(() => import('./SatelliteMap.tsx'))

export function MapPanel() {
  const t = useText()
  const { work, satellite, setSatellite, showDialog } = useStore()
  const [asked, setAsked] = useState(false)
  if (!work) return null
  const placed = work.analysis.layout.lonLat.length > 0 && work.analysis.layout.lonLat.every((p) => p !== null)
  return (
    <section className="map" aria-label={t.map.label}>
      {satellite && placed ? (
        <Suspense fallback={null}>
          <SatelliteMap />
        </Suspense>
      ) : (
        <Drawing />
      )}
      <div className="switch" role="group">
        <button type="button" aria-pressed={!(satellite && placed)} onClick={() => setSatellite(false)}>
          {t.map.drawing}
        </button>
        <button
          type="button"
          aria-pressed={satellite && placed}
          disabled={!placed}
          title={placed ? undefined : t.map.unavailable}
          onClick={() => {
            // The first time, say who learns the location. After a yes, it is a plain switch.
            if (asked) return setSatellite(true)
            setAsked(true)
            showDialog('satellite')
          }}
        >
          {t.map.satellite}
        </button>
      </div>
    </section>
  )
}
