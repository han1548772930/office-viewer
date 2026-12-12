import type { PdfPage } from './pdf-page-plan.ts'
import type { PdfRenderedPage } from './pdf-native-client.ts'
import { documentPrintPageRanges } from '../document/printing/document-print-task.ts'

import { pdfSelectedPageIndices } from './pdf-page-selection.ts'

const pointsPerMillimeter = 72 / 25.4
export const PDF_PRINT_PAPER_SIZES = {
  A3: { width: 297 * pointsPerMillimeter, height: 420 * pointsPerMillimeter },
  A4: { width: 210 * pointsPerMillimeter, height: 297 * pointsPerMillimeter },
  A5: { width: 148 * pointsPerMillimeter, height: 210 * pointsPerMillimeter },
  B4: { width: 250 * pointsPerMillimeter, height: 353 * pointsPerMillimeter },
  B5: { width: 176 * pointsPerMillimeter, height: 250 * pointsPerMillimeter },
  Letter: { width: 612, height: 792 },
  Legal: { width: 612, height: 1008 },
  Tabloid: { width: 792, height: 1224 },
} as const

export interface PdfPrintOptions {
  /** Physical pages by stable ID, in the requested order. Required for selection. */
  pageIds?: readonly string[]
  scope?: 'selection' | 'all' | 'current' | 'odd' | 'even' | 'custom'
  currentPageId?: string
  pageRanges?: string
  copies?: number
  /** Omit to keep each source page's dimensions. Custom sizes use PDF points. */
  paperSize?: keyof typeof PDF_PRINT_PAPER_SIZES | { readonly width: number; readonly height: number }
  orientation?: 'auto' | 'portrait' | 'landscape'
  /** Nonnegative PDF points from each physical paper edge. */
  margins?: { readonly top: number; readonly right: number; readonly bottom: number; readonly left: number }
  reverse?: boolean
  color?: 'color' | 'grayscale'
  includeAnnotations?: boolean
  signal?: AbortSignal
  /** Runs once the pages are ready, before invoking the browser print dialog. */
  onPrepared?: () => void
}

interface NativePrintJob {
  signal: AbortSignal
  check(): void
  render(pageId: string, workingBytes: number, scale: number): Promise<PdfRenderedPage>
}

const PRINT_MEMORY = 384 * 1024 * 1024
const PAGE_LIMIT = 4000

export function pdfPrintPages(pages: readonly PdfPage[], options: PdfPrintOptions): readonly PdfPage[] {
  const scope = options.scope ?? (options.pageIds === undefined ? 'all' : 'selection')
  if (options.pageIds !== undefined && scope !== 'selection') throw new TypeError('Conflicting PDF page selections.')
  let selected: PdfPage[]
  switch (scope) {
    case 'selection':
      selected = pdfSelectedPageIndices(pages, options.pageIds ?? []).map(index => pages[index]!)
      break
    case 'all': selected = pages.slice(); break
    case 'current': {
      const current = pages.find(page => page.id === options.currentPageId)
      if (!current) throw new RangeError('PDF current page not found.')
      selected = [current]
      break
    }
    case 'odd':
    case 'even':
      selected = pages.filter((_, index) => index % 2 === (scope === 'odd' ? 0 : 1))
      break
    case 'custom': {
      const chosen = new Uint8Array(pages.length)
      for (const { start, end } of documentPrintPageRanges(options.pageRanges, pages.length)) chosen.fill(1, start - 1, end)
      selected = pages.filter((_, index) => chosen[index] === 1)
      break
    }
    default: throw new TypeError('Invalid PDF print range.')
  }
  const copies = options.copies ?? 1
  if (!selected.length || !Number.isSafeInteger(copies) || copies < 1 || copies > 999 || selected.length * copies > PAGE_LIMIT
    || (options.reverse !== undefined && typeof options.reverse !== 'boolean')
    || (options.color !== undefined && options.color !== 'color' && options.color !== 'grayscale')
    || (options.includeAnnotations !== undefined && typeof options.includeAnnotations !== 'boolean')) {
    throw new RangeError('Invalid PDF print options or page count.')
  }
  if (options.reverse) selected.reverse()
  return Array.from({ length: copies }, () => selected).flat()
}

/** Fit the rotated source page within the physical paper using PDF points. */
export function pdfPrintLayout(page: PdfPage, options: PdfPrintOptions) {
  const { paperSize, orientation = 'auto', margins = { top: 0, right: 0, bottom: 0, left: 0 } } = options
  const sourceWidth = page.rotation % 180 === 0 ? page.width : page.height
  const sourceHeight = page.rotation % 180 === 0 ? page.height : page.width
  const size = typeof paperSize === 'string'
    ? Object.hasOwn(PDF_PRINT_PAPER_SIZES, paperSize) ? PDF_PRINT_PAPER_SIZES[paperSize] : null
    : paperSize
  if ((size !== undefined && (!size || typeof size !== 'object' || ![size.width, size.height].every(value =>
    Number.isFinite(value) && value >= 1 && value <= 14_400)))
    || (orientation !== 'auto' && orientation !== 'portrait' && orientation !== 'landscape')) {
    throw new RangeError('PDF 打印纸张尺寸或方向无效。')
  }
  if (!margins || ![margins.top, margins.right, margins.bottom, margins.left].every(value => Number.isFinite(value) && value >= 0)) {
    throw new RangeError('PDF 打印页边距必须是非负数。')
  }
  const rawWidth = size?.width ?? sourceWidth, rawHeight = size?.height ?? sourceHeight
  const landscape = orientation === 'landscape' || orientation === 'auto' && sourceWidth > sourceHeight
  const width = landscape ? Math.max(rawWidth, rawHeight) : Math.min(rawWidth, rawHeight)
  const height = landscape ? Math.min(rawWidth, rawHeight) : Math.max(rawWidth, rawHeight)
  const availableWidth = width - margins.left - margins.right
  const availableHeight = height - margins.top - margins.bottom
  if (availableWidth <= 0 || availableHeight <= 0) throw new RangeError('PDF 打印页边距必须为内容保留空间。')
  const scale = Math.min(availableWidth / sourceWidth, availableHeight / sourceHeight)
  const contentWidth = sourceWidth * scale, contentHeight = sourceHeight * scale
  return { width, height, scale, content: {
    x: margins.left + (availableWidth - contentWidth) / 2,
    y: margins.top + (availableHeight - contentHeight) / 2,
    width: contentWidth, height: contentHeight,
  } }
}

/** PDF print uses an isolated frame with only the admitted pages. */
export async function outputNativePdfPrint(
  title: string, pages: readonly PdfPage[], options: PdfPrintOptions, job: NativePrintJob,
): Promise<boolean> {
  job.check()
  const layouts = pages.map(page => pdfPrintLayout(page, options))
  const grayscale = options.color === 'grayscale'
  const frame = document.createElement('iframe')
  frame.title = title
  frame.setAttribute('aria-hidden', 'true')
  Object.assign(frame.style, { position: 'fixed', width: '1px', height: '1px', right: '0', bottom: '0', border: '0', opacity: '0', pointerEvents: 'none' })
  const raster = document.createElement('canvas')
  const bitmaps = new Map<string, { url: string; decodedBytes: number }>()
  let encodedBytes = 0, decodedBytes = 0, released = false
  let output: Window | null = null
  let closeTimer: ReturnType<typeof setTimeout> | undefined
  let settle!: (printed: boolean) => void
  const printed = new Promise<boolean>(resolve => { settle = resolve })
  const afterPrint = () => release(true)
  const cancel = () => release(false)
  const release = (completed: boolean) => {
    if (released) return
    released = true
    if (closeTimer !== undefined) clearTimeout(closeTimer)
    output?.removeEventListener('afterprint', afterPrint)
    job.signal.removeEventListener('abort', cancel)
    for (const { url } of bitmaps.values()) URL.revokeObjectURL(url)
    bitmaps.clear()
    raster.width = raster.height = 1
    frame.remove()
    settle(completed)
  }
  job.signal.addEventListener('abort', cancel, { once: true })
  try {
    document.body.appendChild(frame)
    const target = frame.contentDocument
    output = frame.contentWindow
    if (!target || !output) throw new Error('PDF print frame unavailable.')
    target.title = title
    const style = target.createElement('style')
    const rules = [
      'html,body{margin:0;padding:0}section{display:block;position:relative;overflow:hidden;break-after:page}section:last-child{break-after:auto}',
      'section img{display:block;position:absolute}@media print{html,body{print-color-adjust:exact}}',
    ]
    const sizes = new Map<string, string>()
    const paperNames = layouts.map(({ width, height }) => {
      const key = `${width}:${height}`
      let name = sizes.get(key)
      if (!name) {
        name = `pdf_paper_${sizes.size}`
        sizes.set(key, name)
        rules.push(`@page ${name}{size:${width}pt ${height}pt;margin:0}`)
        if (sizes.size === 1) rules.push(`@page{size:${width}pt ${height}pt;margin:0}`)
      }
      return name
    })
    style.textContent = rules.join('\n')
    target.head.appendChild(style)
    for (const [index, page] of pages.entries()) {
      job.check()
      const { width, height, scale, content } = layouts[index]!
      let bitmap = bitmaps.get(page.id)
      if (!bitmap) {
        const remaining = PRINT_MEMORY - encodedBytes - decodedBytes
        const image = await job.render(page.id, remaining, scale)
        job.check()
        if (image.pixels.byteLength * 4 > remaining) throw new RangeError('PDF print exceeds its memory budget.')
        raster.width = image.width
        raster.height = image.height
        const context = raster.getContext('2d')
        if (!context) throw new Error('PDF print canvas unavailable.')
        const pixels = new Uint8ClampedArray(image.pixels.buffer)
        if (grayscale) {
          for (let i = 0; i < pixels.length; i += 4) {
            const y = 0.2126 * pixels[i]! + 0.7152 * pixels[i + 1]! + 0.0722 * pixels[i + 2]!
            pixels[i] = pixels[i + 1] = pixels[i + 2] = y
          }
        }
        context.putImageData(new ImageData(pixels, image.width, image.height), 0, 0)
        const blob = await new Promise<Blob>((resolve, reject) => raster.toBlob(value =>
          value ? resolve(value) : reject(new Error('PDF print image encoding failed.')), 'image/png'))
        raster.width = raster.height = 1
        job.check()
        encodedBytes += blob.size
        bitmap = { url: URL.createObjectURL(blob), decodedBytes: image.pixels.byteLength }
        bitmaps.set(page.id, bitmap)
      }
      decodedBytes += bitmap.decodedBytes
      if (encodedBytes + decodedBytes > PRINT_MEMORY) throw new RangeError('PDF print exceeds its memory budget.')
      const section = target.createElement('section')
      section.style.setProperty('page', paperNames[index]!)
      section.style.width = `${width}pt`
      section.style.height = `${height}pt`
      const image = target.createElement('img')
      image.alt = `${index + 1}`
      image.src = bitmap.url
      Object.assign(image.style, { left: `${content.x}pt`, top: `${content.y}pt`, width: `${content.width}pt`, height: `${content.height}pt` })
      section.appendChild(image)
      target.body.appendChild(section)
      await image.decode()
    }
    job.check()
    options.onPrepared?.()
    job.check()
    output.focus()
    job.check()
    output.addEventListener('afterprint', afterPrint, { once: true })
    output.print()
    if (!released) closeTimer = setTimeout(cancel, 300_000)
    return await printed
  } catch (error) {
    release(false)
    throw error
  }
}
