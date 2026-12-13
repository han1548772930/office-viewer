import type { DrawCommand } from '../../rendering/contracts.ts'
import { parseColor } from '../../rendering/geometry.ts'
import { imageSourceDimensions } from '../../rendering/image-geometry.ts'
import { SheetPrintError } from './sheet-print-model.ts'

// The same luminance coefficients as CSS grayscale(1). Preserve coverage,
// including transparent ink, antialiased edges and the watermark's alpha.
const gray = (r: number, g: number, b: number) => Math.round(.2126 * r + .7152 * g + .0722 * b)
function ink(value: string, black = false): string {
  const [r, g, b, alpha] = parseColor(value)
  if (!alpha) return 'transparent'
  const shade = black ? 0 : gray(r * 255, g * 255, b * 255)
  if (alpha === 1 && !shade) return '#000000'
  if (alpha === 1 && shade === 255) return '#ffffff'
  return `rgba(${shade},${shade},${shade},${alpha})`
}

/** Only page-local copies are converted. Never recolor a shared drawing or
 * a reusable source that a later colour sheet may still need. */
export function monochromeSheetPrintPage(commands: DrawCommand[], reserve?: (bytes: number) => () => void): () => void {
  const copies = new Map<CanvasImageSource, HTMLCanvasElement>(), release: Array<() => void> = []
  const dispose = () => {
    for (const canvas of copies.values()) canvas.width = canvas.height = 1
    copies.clear()
    for (const free of release.splice(0)) free()
  }
  function image(source: CanvasImageSource): HTMLCanvasElement {
    const prior = copies.get(source)
    if (prior) return prior
    const { width, height } = imageSourceDimensions(source)
    if (!Number.isSafeInteger(width) || !Number.isSafeInteger(height) || width < 1 || height < 1) {
      throw new SheetPrintError('SHEET_PRINT_MEDIA', '黑白打印的图像尺寸无效。')
    }
    if (reserve) release.push(reserve(width * height * 4))
    const canvas = document.createElement('canvas')
    copies.set(source, canvas); canvas.width = width; canvas.height = height
    const context = canvas.getContext('2d')
    if (!context) throw new SheetPrintError('SHEET_PRINT_MEDIA', '无法创建黑白打印图像。')
    const supportsFilter = typeof context.filter === 'string'
    if (supportsFilter) context.filter = 'grayscale(100%)'
    const filtered = supportsFilter && context.filter === 'grayscale(100%)'
    context.drawImage(source, 0, 0, width, height)
    if (!filtered) {
      // Bound temporary readback to one scanline on platforms without filters.
      const free = reserve?.(width * 4)
      try {
        for (let y = 0; y < height; y++) {
          const line = context.getImageData(0, y, width, 1), data = line.data
          for (let i = 0; i < data.length; i += 4) {
            data[i] = data[i + 1] = data[i + 2] = gray(data[i]!, data[i + 1]!, data[i + 2]!)
          }
          context.putImageData(line, 0, y)
        }
      } finally { free?.() }
    }
    return canvas
  }
  try {
    for (const [index, command] of commands.entries()) {
      switch (command.kind) {
        case 'image': commands[index] = { ...command, source: image(command.source) }; break
        case 'text': commands[index] = { ...command, color: ink(command.color, !command.drawingRef) }; break
        case 'line': commands[index] = { ...command, color: ink(command.color) }; break
        case 'polygon': commands[index] = { ...command, fill: ink(command.fill) }; break
        case 'rect': commands[index] = { ...command, fill: ink(command.fill),
          ...(command.stroke ? { stroke: ink(command.stroke) } : {}),
          ...(command.pattern ? { pattern: { ...command.pattern, color: ink(command.pattern.color) } } : {}) }; break
      }
    }
    return dispose
  } catch (error) { dispose(); throw error }
}
