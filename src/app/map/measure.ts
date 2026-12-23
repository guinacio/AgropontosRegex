let context: CanvasRenderingContext2D | null = null

/** The drawn width of a text in pixels, in the font of the page. */
export function textWidth(text: string, size: number, weight = 400): number {
  context ??= document.createElement('canvas').getContext('2d')
  if (!context) return text.length * size * 0.55
  context.font = `${weight} ${size}px "Segoe UI Variable Text", "Segoe UI", system-ui, sans-serif`
  return context.measureText(text).width
}
