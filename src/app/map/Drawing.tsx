import { useEffect, useMemo, useRef, useState } from 'react'
import { centroid, signedArea, type XY } from '../../core/geo/plane.ts'
import { legFails } from '../../core/checks/legs.ts'
import { formatNumber } from '../../core/model/format.ts'
import type { RawReading } from '../../core/model/types.ts'
import { num } from '../../core/model/values.ts'
import { useText } from '../i18n/index.ts'
import { marksOf } from '../state/marks.ts'
import { useStore } from '../state/store.ts'
import { Fit, Minus, Plus } from '../ui/icons.tsx'
import { useSize } from '../ui/useSize.ts'
import { overlap, placeLabel, type Line, type Rect } from './labels.ts'
import { fitView, niceStep, project, zoomAt, type View } from './view.ts'
import { ghostOf } from './ghost.ts'
import { textWidth } from './measure.ts'

const line = (ps: XY[]) => ps.map((p, i) => `${i ? 'L' : 'M'}${p.x.toFixed(1)} ${p.y.toFixed(1)}`).join('')

/** A smooth line through the points, for streams. */
function smooth(ps: XY[]): string {
  let d = `M${ps[0]!.x.toFixed(1)} ${ps[0]!.y.toFixed(1)}`
  for (let i = 0; i < ps.length - 1; i++) {
    const [a, b, c, e] = [ps[Math.max(0, i - 1)]!, ps[i]!, ps[i + 1]!, ps[Math.min(ps.length - 1, i + 2)]!]
    d += `C${(b.x + (c.x - a.x) / 6).toFixed(1)} ${(b.y + (c.y - a.y) / 6).toFixed(1)} ${(c.x - (e.x - b.x) / 6).toFixed(1)} ${(c.y - (e.y - b.y) / 6).toFixed(1)} ${c.x.toFixed(1)} ${c.y.toFixed(1)}`
  }
  return d
}

export function Drawing() {
  const t = useText()
  const { work, selected, select } = useStore()
  const box = useRef<HTMLDivElement>(null)
  const svg = useRef<SVGSVGElement>(null)
  const size = useSize(box)
  const [moved, setMoved] = useState<{ reading: RawReading; view: View } | null>(null)
  const drag = useRef<{ x: number; y: number; view: View; moved: boolean } | null>(null)
  const parcel = work!.state.parcel
  const { analysis } = work!
  const { points } = analysis.layout
  const marks = useMemo(() => marksOf(work!), [work])
  const known = useMemo(() => points.filter((p) => p !== null), [points])
  // The frame follows the document, not every edit, so a fix is seen as a move.
  const fitted = useMemo(() => fitView(known, size), [size, work!.reading, known.length]) // eslint-disable-line
  const reading = work!.reading
  // Another document starts from its own fit.
  const v = moved?.reading === reading ? moved.view : fitted
  const setView = (view: View) => setMoved({ reading, view })

  // React's wheel listener is passive, and zooming must stop the page from scrolling.
  useEffect(() => {
    const el = svg.current
    if (!el) return
    const wheel = (e: WheelEvent) => {
      e.preventDefault()
      const r = el.getBoundingClientRect()
      const at = { x: e.clientX - r.left, y: e.clientY - r.top }
      setMoved((old) => ({ reading, view: zoomAt(old?.reading === reading ? old.view : fitted, size, Math.exp(-e.deltaY * 0.0016), at) }))
    }
    el.addEventListener('wheel', wheel, { passive: false })
    return () => el.removeEventListener('wheel', wheel)
  }, [fitted, size, reading])

  const toScreen = project(v, size)
  const n = parcel.vertices.length
  const px = points.map((p) => p && toScreen(p))
  const whole = n >= 3 && px.every((p) => p !== null)
  const ring = px as XY[]
  const inside = whole ? centroid(ring) : null
  // On screen y grows downwards, so the outward side flips with the sign.
  const turn = whole && signedArea(ring) > 0 ? 1 : -1

  const outward = (a: XY, b: XY): XY => {
    const d = Math.hypot(b.x - a.x, b.y - a.y) || 1
    return { x: (turn * (b.y - a.y)) / d, y: (-turn * (b.x - a.x)) / d }
  }
  const legEnds = (i: number) => [px[i], px[(i + 1) % n]] as const
  const labelAt = (i: number): XY => {
    const [prev, here, next] = [px[(i - 1 + n) % n], px[i]!, px[(i + 1) % n]]
    if (!prev || !next || n < 3) return { x: 0, y: -1 }
    const [o1, o2] = [outward(prev, here), outward(here, next)]
    const d = Math.hypot(o1.x + o2.x, o1.y + o2.y)
    return d < 0.05 ? o1 : { x: (o1.x + o2.x) / d, y: (o1.y + o2.y) / d }
  }

  // Consecutive legs with the same neighbour share one name, and boundaries between neighbours get a line.
  const groups: { name: string; legs: number[] }[] = []
  if (whole) {
    parcel.legs.forEach((l, i) => {
      const last = groups.at(-1)
      if (l.neighbour && last?.name === l.neighbour) last.legs.push(i)
      else groups.push({ name: l.neighbour ?? '', legs: [i] })
    })
    if (groups.length > 1 && groups[0]!.name && groups[0]!.name === groups.at(-1)!.name) groups[0]!.legs.unshift(...groups.pop()!.legs)
  }
  const streams = groups.filter((g) => g.legs.every((i) => parcel.legs[i]!.follows === 'watercourse'))

  const metres = niceStep(90 / v.k)
  const [gx, gy] = [Math.floor((v.cx - size.width / 2 / v.k) / metres) * metres, Math.floor((v.cy - size.height / 2 / v.k) / metres) * metres]
  const gridX = Array.from({ length: Math.ceil(size.width / (metres * v.k)) + 2 }, (_, i) => toScreen({ x: gx + i * metres, y: 0 }).x)
  const gridY = Array.from({ length: Math.ceil(size.height / (metres * v.k)) + 2 }, (_, i) => toScreen({ x: 0, y: gy + i * metres }).y)
  const bar = niceStep(70 / v.k)

  const ghosts = marks.suggestions.flatMap((s) => {
    const i = parcel.vertices.findIndex((x) => x.id === s.vertexId)
    const g = ghostOf(work!, s)
    const [prev, next] = [px[(i - 1 + n) % n], px[(i + 1) % n]]
    return g && prev && next ? [{ s, i, g: toScreen(g), prev, next }] : []
  })
  const corners = parcel.vertices.map((vertex, i) => {
    const p = px[i]
    if (!p) return null
    const o = labelAt(i)
    const suggestion = marks.suggestions.find((s) => s.vertexId === vertex.id)
    const text = suggestion ? t.map.offset(vertex.label, suggestion.offsetM) : vertex.label
    const anchor = suggestion || o.x > 0.35 ? ('start' as const) : o.x < -0.35 ? ('end' as const) : ('middle' as const)
    const at = { x: p.x + (suggestion ? 13 : o.x * 12), y: p.y + (suggestion ? 4 : o.y * 13 + 4) }
    const w = textWidth(text, suggestion ? 12.5 : 11.5, 600)
    return { p, text, anchor, at, box: { x: at.x - (anchor === 'start' ? 0 : anchor === 'end' ? w : w / 2), y: at.y - 12, w, h: 16 } }
  })

  // Neighbour names go last, where they cover no corner name, side or control.
  const names: { i: number; name: string; at: XY; water: boolean }[] = []
  const taken: Rect[] = [
    ...corners.flatMap((c) => (c ? [c.box] : [])),
    { x: size.width - 150, y: 0, w: 150, h: 48 },
    { x: 0, y: size.height - 112, w: 52, h: 112 },
    { x: 0, y: 0, w: 52, h: 64 },
    { x: size.width - bar * v.k - 60, y: size.height - 40, w: bar * v.k + 60, h: 40 },
  ]
  const lines: Line[] = whole ? ring.map((p, i) => [p, ring[(i + 1) % n]!] as const) : []
  for (const g of groups) {
    if (!g.name) continue
    const name = g.name.replace(/,? mat\..*$/, '')
    const width = textWidth(name, 12)
    const middle = (g.legs.length - 1) / 2
    const legs = [...g.legs].sort((a, b) => Math.abs(g.legs.indexOf(a) - middle) - Math.abs(g.legs.indexOf(b) - middle))
    const places = [18, 32, 48, 66].flatMap((far) =>
      legs.flatMap((i) =>
        [0.5, 0.3, 0.7].map((along) => {
          const [p, q] = [ring[i]!, ring[(i + 1) % n]!]
          const o = outward(p, q)
          return { x: p.x + (q.x - p.x) * along + o.x * (far + (Math.abs(o.x) * width) / 2), y: p.y + (q.y - p.y) * along + o.y * far + 4 }
        }),
      ),
    )
    const at = placeLabel(places, width, taken, lines, size)
    taken.push({ x: at.x - width / 2, y: at.y - 12, w: width, h: 17 })
    names.push({ i: g.legs[0]!, name, at, water: streams.includes(g) })
  }
  const areaHa = parcel.areaMethod === 'local' || parcel.crs.kind === 'geographic' ? analysis.measures.localHa : analysis.measures.utmHa

  return (
    <div className="drawing" ref={box}>
      <svg
        ref={svg}
        width={size.width}
        height={size.height}
        data-testid="drawing"
        role="img"
        aria-label={`${t.map.label}. ${t.table.count(n, marks.suggestions.length)}`}
        onPointerDown={(e) => {
          drag.current = { x: e.clientX, y: e.clientY, view: v, moved: false }
        }}
        onPointerMove={(e) => {
          const d = drag.current
          if (!d) return
          const [dx, dy] = [e.clientX - d.x, e.clientY - d.y]
          if (!d.moved && Math.hypot(dx, dy) < 4) return
          if (!d.moved) e.currentTarget.setPointerCapture(e.pointerId)
          d.moved = true
          setView({ ...d.view, cx: d.view.cx - dx / d.view.k, cy: d.view.cy + dy / d.view.k })
        }}
        onPointerUp={() => (drag.current = null)}
        onPointerCancel={() => (drag.current = null)}
      >
        <defs>
          <pattern id="hatch" width="7" height="7" patternUnits="userSpaceOnUse" patternTransform="rotate(45)">
            <path d="M0 0V7" />
          </pattern>
        </defs>
        <g className="grid">
          {gridX.map((x, i) => <path key={`x${i}`} d={`M${x.toFixed(1)} 0V${size.height}`} />)}
          {gridY.map((y, i) => <path key={`y${i}`} d={`M0 ${y.toFixed(1)}H${size.width}`} />)}
        </g>
        {groups.length > 1 &&
          groups.map((g, k) => {
            // A boundary is only drawn where the document names a neighbour.
            if (!g.name && !groups.at(k - 1)!.name) return null
            const i = g.legs[0]!
            const [p, o] = [ring[i]!, labelAt(i)]
            return <path key={`b${i}`} className="border" d={`M${p.x} ${p.y}l${o.x * 2000} ${o.y * 2000}`} />
          })}
        {streams.map((g) => {
          const ps = [...g.legs.map((i) => ring[i]!), ring[(g.legs.at(-1)! + 1) % n]!]
          const shifted = ps.map((p, k) => {
            const o = labelAt((g.legs[0]! + k) % n)
            return { x: p.x + o.x * 5, y: p.y + o.y * 5 }
          })
          const [a, b, y, z] = [shifted[0]!, shifted[1]!, shifted.at(-2)!, shifted.at(-1)!]
          const past = (p: XY, q: XY): XY => {
            const d = Math.hypot(p.x - q.x, p.y - q.y) || 1
            return { x: p.x + ((p.x - q.x) / d) * 70, y: p.y + ((p.y - q.y) / d) * 70 + 14 }
          }
          return <path key={`s${g.legs[0]}`} className="stream" d={smooth([past(a, b), ...shifted, past(z, y)])} />
        })}
        {whole && <path className="fill" d={`${line(ring)}Z`} />}
        {parcel.legs.map((l, i) => {
          const [p, q] = legEnds(i)
          if (!p || !q || n < 2) return null
          const assumed = analysis.layout.assumedLegs.includes(i)
          const bad = analysis.legs[i] && legFails(analysis.legs[i])
          return <path key={l.from} className={assumed ? 'side assumed' : bad ? 'side bad' : 'side'} d={line([p, q])} />
        })}
        {ghosts.map(({ s, g, prev, next }) => (
          <g key={s.vertexId} className="ghost">
            <path d={line([prev, g, next])} />
            <circle cx={g.x} cy={g.y} r="3.6" />
          </g>
        ))}
        {parcel.legs.map((l, i) => {
          const [p, q] = legEnds(i)
          const c = analysis.legs[i]
          if (!p || !q || (c && legFails(c))) return null
          const long = Math.hypot(q.x - p.x, q.y - p.y)
          const shown = c?.distance ?? num(l.distance)
          const assumed = analysis.layout.assumedLegs.includes(i)
          const text = assumed ? t.map.assumed : shown === null ? '' : formatNumber(shown, 2, t.locale)
          if (!text) return null
          const o = outward(p, q)
          let turned = (Math.atan2(q.y - p.y, q.x - p.x) * 180) / Math.PI
          if (turned > 90) turned -= 180
          if (turned < -90) turned += 180
          // A length slides along its side to clear the corner names, and is left out if it cannot.
          const w = textWidth(text, 10.5)
          const [ux, uy] = [(q.x - p.x) / long, (q.y - p.y) / long]
          const spot = [0.5, 0.4, 0.6, 0.3, 0.7]
            .map((k) => ({ k, x: p.x + ux * long * k - o.x * 9, y: p.y + uy * long * k - o.y * 9 }))
            .find(({ k, x, y }) => {
              if (Math.min(k, 1 - k) * long < w / 2 + 6) return false
              const [bw, bh] = [Math.abs(ux) * w + Math.abs(uy) * 9, Math.abs(uy) * w + Math.abs(ux) * 9]
              return corners.every((c) => !c || overlap(c.box, { x: x - bw / 2, y: y - bh / 2, w: bw, h: bh }) < 4)
            })
          if (!spot) return null
          const { x, y } = spot
          return (
            <text key={l.from} className="length" x={x} y={y + 3.5} textAnchor="middle" transform={`rotate(${turned.toFixed(1)} ${x.toFixed(1)} ${y.toFixed(1)})`}>
              {text}
            </text>
          )
        })}
        {names.map((l) => (
          <text key={l.i} className={l.water ? 'neighbour water' : 'neighbour'} x={l.at.x} y={l.at.y} textAnchor="middle">
            {l.name}
          </text>
        ))}
        {inside && areaHa !== null && (
          <text className="area" x={inside.x} y={inside.y} textAnchor="middle">
            {t.map.area(areaHa)}
            {parcel.mode === 'unanchored' && (
              <tspan className="no-place" x={inside.x} dy="20">
                {t.map.unanchored}
              </tspan>
            )}
          </text>
        )}
        {parcel.vertices.map((vertex, i) => {
          const corner = corners[i]
          if (!corner) return null
          const { p, text, at, anchor } = corner
          const mark = marks.vertex.get(vertex.id)
          return (
            <g key={vertex.id} className={['corner', mark, selected === vertex.id && 'active'].filter(Boolean).join(' ')} data-corner={vertex.id} onClick={() => select(vertex.id)}>
              <circle className="touch" cx={p.x} cy={p.y} r="13" />
              {selected === vertex.id && <circle className="halo" cx={p.x} cy={p.y} r="9.500" />}
              <circle className="dot" cx={p.x} cy={p.y} r={mark === 'error' ? 5.6 : 3.8} />
              <text x={at.x} y={at.y} textAnchor={anchor}>
                {text}
              </text>
            </g>
          )
        })}
        {known.length > 0 && (
          <>
            <g className="north" transform="translate(26 46)">
              <path d="M0-15 6 9 0 5-6 9z" />
              <text y="-20" textAnchor="middle">N</text>
            </g>
            <g className="scale" transform={`translate(${size.width - bar * v.k - 34} ${size.height - 14})`}>
              <path d={`M0-5V0H${bar * v.k}V-5M${(bar * v.k) / 2}-3V0`} />
              <text y="-9" textAnchor="middle">0</text>
              <text x={bar * v.k} y="-9" textAnchor="middle">
                {bar >= 1000 ? `${bar / 1000} km` : `${formatNumber(bar, bar < 1 ? 1 : 0, t.locale)} m`}
              </text>
            </g>
          </>
        )}
      </svg>
      {known.length === 0 && <p className="empty">{t.map.empty}</p>}
      <div className="zoom">
        <button type="button" className="icon" aria-label={t.map.zoomIn} onClick={() => setView(zoomAt(v, size, 1.4))}>
          <Plus />
        </button>
        <button type="button" className="icon" aria-label={t.map.zoomOut} onClick={() => setView(zoomAt(v, size, 1 / 1.4))}>
          <Minus />
        </button>
        <button type="button" className="icon" aria-label={t.map.fit} onClick={() => setView(fitView(known, size))}>
          <Fit />
        </button>
      </div>
    </div>
  )
}
