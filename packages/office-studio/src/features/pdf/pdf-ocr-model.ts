import type { PdfPage } from './pdf-page-plan.ts'
import type { NativePdfTaskOptions, PdfSearchRectangle } from './pdf-native-client.ts'

export interface PdfOcrSpan extends PdfSearchRectangle {
  readonly text: string
  readonly line: number
  readonly order: number
  readonly confidence?: number
}

export interface PdfOcrSelection {
  readonly pageId: string
  readonly spans: readonly PdfOcrSpan[]
}

export interface PdfOcrOptions extends NativePdfTaskOptions {
  readonly pageIds?: readonly string[]
  readonly languages?: readonly string[]
  readonly dpi?: number
  readonly mode?: 'searchable'
  onProgress?(completedPages: number, totalPages: number): void
}

export interface PdfEditableOcrOptions extends Omit<PdfOcrOptions, 'mode'> { readonly fileName?: string }

/** A per-job recognizer. Coordinates describe the displayed, cropped and rotated page. */
export interface PdfOcrService {
  recognize(png: Blob, signal: AbortSignal): Promise<readonly PdfOcrSpan[]>
  dispose(): void
}

/** Stop awaiting the host even if its recognizer ignores cancellation. */
export async function recognizePdfPage(service: PdfOcrService, png: Blob, signal: AbortSignal): Promise<readonly PdfOcrSpan[]> {
  signal.throwIfAborted()
  let cancel!: () => void
  const aborted = new Promise<never>((_, reject) => {
    cancel = () => reject(signal.reason)
    signal.addEventListener('abort', cancel, { once: true })
  })
  try {
    const result = await Promise.race([aborted, Promise.resolve().then(() => {
      signal.throwIfAborted()
      return service.recognize(png, signal)
    })])
    signal.throwIfAborted()
    return result
  } finally {
    signal.removeEventListener('abort', cancel)
  }
}

export type PdfOcrServiceFactory = (options: Readonly<{
  unitId: string; languages: readonly string[]; dpi: number
}>) => PdfOcrService

export interface NativePdfOcrPage {
  readonly sourceIndex: number
  readonly rotation: PdfPage['rotation']
  readonly spans: readonly PdfOcrSpan[]
}

export interface PdfOcrUsage { spans: number; bytes: number }
const encoder = new TextEncoder()

export function preparePdfOcrPage(spans: readonly PdfOcrSpan[], index: number, rotation: PdfPage['rotation'],
  usage: PdfOcrUsage): NativePdfOcrPage {
  if (!Array.isArray(spans) || spans.length > 4096) throw new TypeError('Invalid PDF recognition page.')
  const positions = new Set<string>()
  const validated = Array.from(spans as readonly PdfOcrSpan[], span => {
    if (!span) throw new TypeError('Invalid PDF recognition span.')
    const { text, x, y, width, height, line, order, confidence } = span
    if (typeof text !== 'string' || text.length > 16_384 || !text.trim() || /[\u0000-\u001f\u007f-\u009f]/u.test(text)
      || ![x, y, width, height].every(Number.isFinite) || x < 0 || y < 0 || width <= 0 || height <= 0
      || x + width > 1 + Number.EPSILON || y + height > 1 + Number.EPSILON
      || ![line, order].every(value => Number.isSafeInteger(value) && value >= 0 && value <= 0xffff_ffff)
      || confidence !== undefined && (!Number.isFinite(confidence) || confidence < 0 || confidence > 1)) {
      throw new TypeError('Invalid PDF recognition span.')
    }
    const size = encoder.encode(text).length
    usage.bytes += size
    if (size > 16_384 || usage.bytes > 4 * 1024 * 1024 || ++usage.spans > 64_000) throw new RangeError('PDF recognition text exceeds the job budget.')
    const position = line + ':' + order
    if (positions.has(position)) throw new TypeError('Duplicate reading order in PDF recognition.')
    positions.add(position)
    return { text, x, y, width, height, line, order, ...(confidence === undefined ? {} : { confidence }) }
  })
  return { sourceIndex: index, rotation, spans: validated }
}

export function preparePdfOcr(selections: readonly PdfOcrSelection[], pages: readonly PdfPage[]): NativePdfOcrPage[] {
  if (!Array.isArray(selections) || selections.length > pages.length) throw new TypeError('Invalid PDF recognition pages.')
  const indices = new Map(pages.map((page, index) => [page.id, index]))
  const visited = new Set<string>()
  const usage = { spans: 0, bytes: 0 }
  return Array.from(selections as readonly PdfOcrSelection[], selection => {
    const index = indices.get(selection?.pageId)
    if (index === undefined || visited.has(selection.pageId)) {
      throw new TypeError('Invalid PDF recognition page.')
    }
    visited.add(selection.pageId)
    return preparePdfOcrPage(selection.spans, index, pages[index]!.rotation, usage)
  })
}
