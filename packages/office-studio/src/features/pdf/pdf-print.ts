import type { PdfPage } from './pdf-page-plan.ts'
import type { PdfRenderedPage } from './pdf-native-client.ts'
import { documentPrintPageRanges } from '../document/printing/document-print-task.ts'

export interface PdfPrintOptions {
  scope?: 'all' | 'current' | 'odd' | 'even' | 'custom'
  currentPageId?: string
  pageRanges?: string
  copies?: number
  reverse?: boolean
  color?: 'color' | 'grayscale'
  includeAnnotations?: boolean
  signal?: AbortSignal
}

interface NativePrintJob {
  signal: AbortSignal
  check(): void
  render(pageId: string, workingBytes: number): Promise<PdfRenderedPage>
  onClosed(): void
}

const PRINT_MEMORY = 384 * 1024 * 1024
const PAGE_LIMIT = 4000

export function pdfPrintPages(pages: readonly PdfPage[], options: PdfPrintOptions): readonly PdfPage[] {
  const scope = options.scope ?? 'all'
  let selected: PdfPage[]
  switch (scope) {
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

/** PDF print uses an isolated frame with native page sizes and only the admitted pages. */
export async function outputNativePdfPrint(
  title: string, pages: readonly PdfPage[], grayscale: boolean, job: NativePrintJob,
): Promise<boolean> {
  job.check()
  const frame = document.createElement('iframe')
  frame.title = title
  frame.setAttribute('aria-hidden', 'true')
  Object.assign(frame.style, { position: 'fixed', width: '1px', height: '1px', right: '0', bottom: '0', border: '0', opacity: '0', pointerEvents: 'none' })
  const raster = document.createElement('canvas')
  const bitmaps = new Map<string, { url: string; decodedBytes: number }>()
  let encodedBytes = 0, decodedBytes = 0, released = false
  let output: Window | null = null
  let closeTimer: ReturnType<typeof setTimeout> | undefined
  const release = () => {
    if (released) return
    released = true
    if (closeTimer) clearTimeout(closeTimer)
    output?.removeEventListener('afterprint', release)
    job.signal.removeEventListener('abort', release)
    for (const { url } of bitmaps.values()) URL.revokeObjectURL(url)
    raster.width = raster.height = 1
    frame.remove()
    job.onClosed()
  }
  job.signal.addEventListener('abort', release, { once: true })
  try {
    document.body.appendChild(frame)
    const target = frame.contentDocument
    output = frame.contentWindow
    if (!target || !output) throw new Error('PDF print frame unavailable.')
    target.title = title
    const style = target.createElement('style')
    const rules = [
      'html,body{margin:0;padding:0}section{display:block;overflow:hidden;break-after:page}section:last-child{break-after:auto}',
      'section img{display:block;width:100%;height:100%}@media print{html,body{print-color-adjust:exact}}',
    ]
    const sizes = new Map<string, string>()
    const paperSizes = pages.map(page => {
      const { width, height } = page.rotation % 180 === 0 ? page : { width: page.height, height: page.width }
      const key = `${width}:${height}`
      let name = sizes.get(key)
      if (!name) {
        name = `pdf_paper_${sizes.size}`
        sizes.set(key, name)
        rules.push(`@page ${name}{size:${width}pt ${height}pt;margin:0}`)
        if (sizes.size === 1) rules.push(`@page{size:${width}pt ${height}pt;margin:0}`)
      }
      return { name, width, height }
    })
    style.textContent = rules.join('\n')
    target.head.appendChild(style)
    for (const [index, page] of pages.entries()) {
      job.check()
      let bitmap = bitmaps.get(page.id)
      if (!bitmap) {
        const remaining = PRINT_MEMORY - encodedBytes - decodedBytes
        const image = await job.render(page.id, remaining)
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
      const paper = paperSizes[index]!
      const section = target.createElement('section')
      section.style.setProperty('page', paper.name)
      section.style.width = `${paper.width}pt`
      section.style.height = `${paper.height}pt`
      const image = target.createElement('img')
      image.alt = `${index + 1}`
      image.src = bitmap.url
      section.appendChild(image)
      target.body.appendChild(section)
      await image.decode()
    }
    job.check()
    output.addEventListener('afterprint', release, { once: true })
    output.focus()
    job.check()
    output.print()
    if (!released) closeTimer = setTimeout(release, 300_000)
    return true
  } catch (error) {
    release()
    throw error
  }
}
