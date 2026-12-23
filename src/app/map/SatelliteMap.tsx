import * as maplibregl from 'maplibre-gl'
import 'maplibre-gl/dist/maplibre-gl.css'
// oxlint-disable-next-line import/default
import workerUrl from 'maplibre-gl/dist/maplibre-gl-worker.mjs?url'
import { useEffect, useRef, useState } from 'react'
import type { LonLat } from '../../core/geo/crs.ts'
import { useText } from '../i18n/index.ts'
import { marksOf } from '../state/marks.ts'
import { useStore } from '../state/store.ts'

// Without this the built app looks for the worker in a place that does not exist.
maplibregl.setWorkerUrl(workerUrl)

/** Sentinel-2 cloudless 2016 by EOX, CC BY 4.0. No key and no account. */
const TILES = 'https://tiles.maps.eox.at/wmts/1.0.0/s2cloudless_3857/default/g/{z}/{y}/{x}.jpg'
const CREDIT = '<a href="https://s2maps.eu" target="_blank" rel="noreferrer">Sentinel-2 cloudless</a> by <a href="https://eox.at" target="_blank" rel="noreferrer">EOX IT Services GmbH</a> (Contains modified Copernicus Sentinel data 2016)'

export default function SatelliteMap() {
  const t = useText()
  const { work, selected, select } = useStore()
  const host = useRef<HTMLDivElement>(null)
  const map = useRef<maplibregl.Map | null>(null)
  const [ready, setReady] = useState(false)
  const [failed, setFailed] = useState(false)
  const { parcel } = work!.state
  const lonLat = work!.analysis.layout.lonLat as LonLat[]

  useEffect(() => {
    const m = new maplibregl.Map({
      container: host.current!,
      attributionControl: { compact: false },
      style: {
        version: 8,
        sources: { sentinel: { type: 'raster', tiles: [TILES], tileSize: 256, maxzoom: 14, attribution: CREDIT } },
        layers: [
          { id: 'paper', type: 'background', paint: { 'background-color': '#dfe6e8' } },
          { id: 'sentinel', type: 'raster', source: 'sentinel' },
        ],
      },
    })
    m.addControl(new maplibregl.NavigationControl({ showCompass: false }), 'bottom-left')
    m.on('error', () => setFailed(true))
    m.on('sourcedata', (e) => {
      if (e.sourceId === 'sentinel' && e.tile) setFailed(false)
    })
    m.on('load', () => {
      m.addSource('plot', { type: 'geojson', data: { type: 'FeatureCollection', features: [] } })
      m.addSource('corners', { type: 'geojson', data: { type: 'FeatureCollection', features: [] } })
      m.addLayer({ id: 'fill', type: 'fill', source: 'plot', paint: { 'fill-color': '#ffffff', 'fill-opacity': 0.12 } })
      m.addLayer({ id: 'side', type: 'line', source: 'plot', paint: { 'line-color': '#ffffff', 'line-width': 2.6 } })
      m.addLayer({
        id: 'corner', type: 'circle', source: 'corners',
        paint: { 'circle-radius': ['case', ['get', 'active'], 8, 5], 'circle-color': ['match', ['get', 'mark'], 'error', '#c93a22', 'attention', '#e0a02c', '#0b5d6b'], 'circle-stroke-color': '#ffffff', 'circle-stroke-width': 2 },
      })
      m.on('click', 'corner', (e) => select(String(e.features?.[0]?.properties.id)))
      m.on('mouseenter', 'corner', () => (m.getCanvas().style.cursor = 'pointer'))
      m.on('mouseleave', 'corner', () => (m.getCanvas().style.cursor = ''))
      setReady(true)
    })
    map.current = m
    return () => {
      m.remove()
      map.current = null
    }
  }, [select])

  useEffect(() => {
    const m = map.current
    if (!m || !ready) return
    const marks = marksOf(work!)
    const ring = lonLat.map((p) => [p.lon, p.lat])
    void (m.getSource('plot') as maplibregl.GeoJSONSource).setData({ type: 'Feature', properties: {}, geometry: { type: 'Polygon', coordinates: [[...ring, ring[0]!]] } })
    void (m.getSource('corners') as maplibregl.GeoJSONSource).setData({
      type: 'FeatureCollection',
      features: parcel.vertices.map((v, i) => ({ type: 'Feature', properties: { id: v.id, mark: marks.vertex.get(v.id) ?? '', active: v.id === selected }, geometry: { type: 'Point', coordinates: ring[i]! } })),
    })
  }, [ready, work, selected, lonLat, parcel])

  useEffect(() => {
    if (!ready) return
    const bounds = new maplibregl.LngLatBounds()
    for (const p of lonLat) bounds.extend([p.lon, p.lat])
    map.current?.fitBounds(bounds, { padding: 60, duration: 0, maxZoom: 16 })
  }, [ready, work!.reading]) // eslint-disable-line

  return (
    <>
      <div ref={host} className="satellite" data-testid="satellite" data-ready={ready} />
      <p className="map-note">{failed ? t.map.failed : t.map.coarse}</p>
    </>
  )
}
