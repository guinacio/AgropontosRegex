import { PDFDocument, rgb, StandardFonts, type PDFFont, type PDFPage } from 'pdf-lib'
import type { Box } from '../../src/core/model/types.ts'

/** One word. A tagged word reports where it was drawn. */
export type Word = { text: string; bold?: boolean; tag?: string; bar?: number }
export type Align = 'justify' | 'center' | 'left'

const A4: [number, number] = [595.28, 841.89]
const INK = rgb(0.13, 0.14, 0.15)

/** Turns "plain **bold** {tag|text}" into words. A tagged text keeps its spaces and never breaks. */
export function words(source: string): Word[] {
  const out: Word[] = []
  let bold = false
  const pattern = /\*\*|\{([\w.]*)\|([^}]*)\}([.,;)]?)|\[\[(\d+)\]\]([.,;]?)|[^\s{*[]+|\s+/g
  let glue = false
  for (const m of source.matchAll(pattern)) {
    const [all, tag, text, tail, bar, barTail] = m
    if (all === '**') bold = !bold
    else if (/^\s+$/.test(all)) glue = false
    else {
      const word: Word = bar !== undefined ? { text: barTail ?? '', bar: Number(bar) } : { text: tag === undefined ? all : text! + (tail ?? ''), ...(tag && { tag }) }
      if (bold) word.bold = true
      if (glue) (word as Word & { glue?: boolean }).glue = true
      out.push(word)
      glue = true
    }
  }
  return out
}

export class Sheet {
  readonly boxes: Record<string, Box> = {}
  private doc!: PDFDocument
  private regular!: PDFFont
  private strong!: PDFFont
  private page!: PDFPage
  private y = 0
  private count = 0
  private readonly margin: number
  private readonly size: number
  private readonly leading: number

  private constructor(margin: number, size: number, leading: number) {
    this.margin = margin
    this.size = size
    this.leading = leading
  }

  static async open({ typewriter = false, margin = 62, size = 11, leading = 1.62, title = '' } = {}): Promise<Sheet> {
    const s = new Sheet(margin, size, leading)
    s.doc = await PDFDocument.create()
    s.doc.setTitle(title)
    s.doc.setProducer('AgroPontos, gerador de documentos fictícios')
    s.doc.setCreator('AgroPontos')
    // A fixed date keeps the files identical from one run to the next.
    s.doc.setCreationDate(new Date(0))
    s.doc.setModificationDate(new Date(0))
    s.regular = await s.doc.embedFont(typewriter ? StandardFonts.Courier : StandardFonts.TimesRoman)
    s.strong = await s.doc.embedFont(typewriter ? StandardFonts.CourierBold : StandardFonts.TimesRomanBold)
    s.newPage()
    return s
  }

  newPage() {
    this.page = this.doc.addPage(A4)
    this.count++
    this.y = A4[1] - this.margin
    this.page.drawText('Documento fictício, gerado para testes do AgroPontos. Não descreve imóvel ou pessoa real.', { x: this.margin, y: 30, size: 7.5, font: this.regular, color: rgb(0.45, 0.47, 0.5) })
  }

  gap(points: number) {
    this.y -= points
  }

  rule() {
    this.page.drawLine({ start: { x: this.margin, y: this.y }, end: { x: A4[0] - this.margin, y: this.y }, thickness: 0.7, color: INK })
    this.y -= 4
  }

  private put(word: Word, x: number, size: number): void {
    const font = word.bold ? this.strong : this.regular
    let at = x
    if (word.bar) {
      this.page.drawRectangle({ x, y: this.y - 1.5, width: word.bar, height: size * 0.86, color: INK })
      at += word.bar
    }
    if (word.text) this.page.drawText(word.text, { x: at, y: this.y, size, font, color: INK })
    if (word.tag) {
      const clean = word.text.replace(/[.,;)]$/, '')
      const pad = 1.2
      this.boxes[word.tag] = {
        page: this.count,
        x: (at - pad) / A4[0],
        y: (A4[1] - this.y - size * 0.78) / A4[1],
        w: (font.widthOfTextAtSize(clean, size) + 2 * pad) / A4[0],
        h: (size * 1.04) / A4[1],
      }
    }
  }

  private width(word: Word, size: number) {
    return (word.bar ?? 0) + (word.bold ? this.strong : this.regular).widthOfTextAtSize(word.text, size)
  }

  paragraph(source: string, { align = 'justify' as Align, size = this.size } = {}) {
    const space = this.regular.widthOfTextAtSize(' ', size)
    const room = A4[0] - 2 * this.margin
    const units: Word[][] = []
    for (const w of words(source)) {
      if ((w as Word & { glue?: boolean }).glue && units.length) units.at(-1)!.push(w)
      else units.push([w])
    }
    const unitWidth = (u: Word[]) => u.reduce((s, w) => s + this.width(w, size), 0)
    let line: Word[][] = []
    let used = 0
    const flush = (last: boolean) => {
      if (!line.length) return
      if (this.y < 58) this.newPage()
      const natural = line.reduce((s, u) => s + unitWidth(u), 0)
      const wide = (room - natural) / (line.length - 1)
      // A line with few words stays ragged, as stretching it would look wrong.
      const between = align === 'justify' && !last && line.length > 1 && wide < space * 3.2 ? wide : space
      let x = this.margin + (align === 'center' ? (room - natural - space * (line.length - 1)) / 2 : 0)
      for (const u of line) {
        for (const w of u) {
          this.put(w, x, size)
          x += this.width(w, size)
        }
        x += between
      }
      this.y -= size * this.leading
      line = []
      used = 0
    }
    for (const u of units) {
      const w = unitWidth(u)
      if (line.length && used + space + w > room) flush(false)
      used += (line.length ? space : 0) + w
      line.push(u)
    }
    flush(true)
    this.y -= size * 0.55
  }

  /** Cells use the same markup as paragraphs. Columns are given as fractions of the text width. */
  table(columns: number[], rows: string[][], { size = 8.2, header = 1 } = {}) {
    const room = A4[0] - 2 * this.margin
    rows.forEach((row, r) => {
      if (this.y < 60) this.newPage()
      let x = this.margin
      row.forEach((source, c) => {
        let at = x + 3
        for (const w of words(source)) {
          const word = r < header ? { ...w, bold: true } : w
          if (!(w as Word & { glue?: boolean }).glue && at > x + 3) at += this.regular.widthOfTextAtSize(' ', size)
          this.put(word, at, size)
          at += this.width(word, size)
        }
        x += columns[c]! * room
      })
      this.page.drawLine({ start: { x: this.margin, y: this.y - 4 }, end: { x: A4[0] - this.margin, y: this.y - 4 }, thickness: r < header ? 0.7 : 0.25, color: INK })
      this.y -= size * 1.95
    })
  }

  save = () => this.doc.save({ useObjectStreams: false })
}
