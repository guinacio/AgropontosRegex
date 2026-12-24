# AgroPontos

Open a scanned Brazilian land registry page (*matrícula*), see the plot it describes, find the numbers that do not agree with each other, fix them beside the page, and export to GIS.

![A page on the left with one doubtful digit, the plot, the checks and the table of vertices on the right](docs/screenshot.png)

**[Try the demo](https://guinacio.github.io/AgropontosRegex/)** with the fictitious documents, in the browser. Reading your own pages needs the local app below.

The interface is in Portuguese, with English one click away. The documents in the screenshot and in `fixtures/` are fictitious.

## What it does

- **Reads** coordinate lists, azimuth and distance traverses, and old quadrant bearings (*rumos*), over several pages, in UTM or latitude and longitude, with decimal commas or points.
- **Checks** the printed numbers against each other: segments, area, perimeter, closure, datum and zone, number shape, crossing lines and legibility. Tolerances come from the precision the document prints.
- **Suggests** a correction only when exactly one changed digit makes both neighbouring segments agree. You decide; nothing is changed on its own.
- **Exports** KML, GeoJSON and CSV, including the `N,E` and `NOME,LONG,LAT` layouts of the 2023 version. The work can be saved to a project file and opened again.
- **Works without an API key** with the fictitious samples and with points you type or paste. Only the reading of your own pages needs a key.

It supports SIRGAS 2000, WGS 84 and SAD 69, in UTM zones 18 to 25. Other datums are named and refused, not guessed.

**This is a checking aid with no legal value.** A clean result means no disagreement was found, not that the document is right.

## Run it

You need [Node.js](https://nodejs.org) 22.18 or later and [pnpm](https://pnpm.io).

```
pnpm install
pnpm build
pnpm start
```

Open <http://127.0.0.1:5180>. The server accepts connections from this computer only.

To read your own pages, create a file named `.env` in this folder and start again:

```
ANTHROPIC_API_KEY=your-key
```

`AGROPONTOS_MODEL` chooses another model and `PORT` another port.

## What leaves your computer

A *matrícula* holds names, CPF numbers and addresses, so:

- Nothing is sent until you choose the pages and confirm. You can cover any part of a page first, and the covered pixels are erased from the image before it is sent.
- The chosen page images go to Anthropic, which runs the reading model. The default model requires the provider to keep the data for 30 days. The same screen says so.
- The satellite background is off until you turn it on, because asking for the images tells the tile service where the property is.
- The server logs counts and durations, never page content. Page images are not stored in project files.
- Neighbour names stay out of KML, GeoJSON and CSV unless you tick the box. A project file does keep them.

## How well does it read?

The sample readings shown in the app are written by hand and labelled that way. They are not the model's answers: `utm-misread`, for example, has a wrong digit on purpose.

On 24 December 2026 `claude-opus-5-6` read the seven fictitious documents once. Its answers are in `fixtures/*/model-reading.json`.

- On `utm-misread`, `utm-prose`, `sigef-table`, `two-pages` and `sad69-traverse`, every corner name, coordinate, altitude, bearing, distance, datum, area and perimeter matched what is printed. `pnpm record` counts a value as different when the model keeps the unit ("220,21 m").
- On `rumos-1978` it returned the first corner again at the end, as asked, but described it in other words ("marco onde teve início"). The app recognises this as the first corner, so it finds the six corners and gives the same results for segments, area and closure as with the hand-written reading.
- It returned no corners for `not-a-matricula`.

One run on fictitious documents does not measure accuracy on real ones. `pnpm record` repeats it; it needs a key and costs money.

## Develop

```
pnpm dev:server     the local server, on port 5180
pnpm dev            the interface, on port 5173
pnpm typecheck
pnpm lint
pnpm test           unit tests
pnpm build && pnpm build:demo && pnpm test:e2e
pnpm fixtures       writes the fictitious documents again
```

The browser tests need `pnpm exec playwright install chromium` once, or `BROWSER_PATH` set to an installed Chromium browser. `pnpm build:demo` makes a static copy with the samples only, in `dist/demo`.

| Folder | What it holds |
|---|---|
| `src/core` | Parsing, geometry, checks, edits and export. No browser, network or React |
| `src/reader` | Turns page images into text exactly as printed. The model transcribes, `core` interprets |
| `src/server` | The local server that holds the key |
| `src/app` | The interface |
| `fixtures` | Fictitious documents, the truth behind each one, and their readings |

## Known limits

- Handwriting and several plots in one document are not supported.
- SAD 69 is converted with one national set of parameters, usually good to about 1 m and worse in the Amazon basin.
- A stretch with no bearing, such as a stream, is drawn as a straight line and marked as assumed. The area is then not compared.
- Magnetic declination is not calculated. You can type a rotation in the settings.

The Python version from 2023 is in this repository's history.

## Licence

MIT
