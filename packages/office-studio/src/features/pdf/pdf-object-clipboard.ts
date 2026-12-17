import { PdfObjectKind } from './pdf-kinds.ts'
import type { PdfPage } from './pdf-page-plan.ts'
import { pdfCssPxToPoints } from './pdf-unit-controls.ts'
import type { PdfAnnotationBounds, PdfPoint } from './pdf-annotation-model.ts'
import { MAX_PAGE_CONTENT_OBJECTS, MAX_PDF_IMAGE_BYTES, normalizeContentObject, type PdfContentObjectInput } from './pdf-content-object-model.ts'

export interface PdfObjectClipboardData {
  readonly object: Readonly<PdfContentObjectInput>
  readonly image?: Blob
}

export function normalizePdfObjectClipboard(data: PdfObjectClipboardData): PdfObjectClipboardData {
  const object = normalizeContentObject(data?.object)
  const image = data.image
  if (object.kind === PdfObjectKind.IMAGE) {
    if (!(image instanceof Blob) || image.size === 0 || image.size > MAX_PDF_IMAGE_BYTES) {
      throw new TypeError('PDF clipboard image data is missing or exceeds the image budget.')
    }
    return Object.freeze({ object, image })
  }
  if (image !== undefined) throw new TypeError('Only a PDF image can contain clipboard image data.')
  return Object.freeze({ object })
}

export function normalizePdfClipboardBatch(data: readonly PdfObjectClipboardData[]): readonly PdfObjectClipboardData[] {
  if (!Array.isArray(data) || !data.length || data.length > MAX_PAGE_CONTENT_OBJECTS) throw new RangeError('Invalid PDF clipboard selection size.')
  let bytes = 0
  const resources = new Set<Blob>()
  const result: PdfObjectClipboardData[] = []
  for (const item of data) {
    const payload = normalizePdfObjectClipboard(item)
    if (payload.image && !resources.has(payload.image)) {
      resources.add(payload.image)
      bytes += payload.image.size
      if (bytes > MAX_PDF_IMAGE_BYTES) throw new RangeError('PDF clipboard image budget exceeded.')
    }
    result.push(payload)
  }
  return Object.freeze(result)
}

export function pdfClipboardObjectBounds(bounds: PdfAnnotationBounds, x: number, y: number): PdfAnnotationBounds {
  const width = bounds[2] - bounds[0], height = bounds[3] - bounds[1]
  const left = Math.max(0, Math.min(1 - width, x - width / 2))
  const top = Math.max(0, Math.min(1 - height, y - height / 2))
  return [left, top, left + width, top + height]
}

export function pdfClipboardObjectText(object: Readonly<PdfContentObjectInput>): string {
  const body = object.body
  if (body?.kind === PdfObjectKind.PARAGRAPH) return body.blocks.map(block => block.text).join('\n')
  if (body?.kind === PdfObjectKind.LIST) return body.items.map(block => block.text).join('\n')
  if (body?.kind === PdfObjectKind.TABLE) {
    // Merged cells retain their old text for unmerge. Only the anchor is displayed.
    const visible = body.cells.map(cell => cell.text)
    for (const { top, bottom, left, right } of body.merges) {
      for (let row = top; row <= bottom; row++) {
        const start = row * body.columnCount
        visible.fill('', start + left + Number(row === top), start + right + 1)
      }
    }
    const rows: string[] = []
    for (let row = 0; row < body.rowCount; row++) {
      rows.push(visible.slice(row * body.columnCount, (row + 1) * body.columnCount).join('\t'))
    }
    return rows.join('\n')
  }
  return object.text || ''
}

// A snapshot stores only the displayed physical frame, never a live page or its resources.
type ClipboardFrame = Pick<PdfPage, 'width' | 'height' | 'rotation'>
function displaySize(page: ClipboardFrame): readonly [number, number] {
  return page.rotation % 180 === 0 ? [page.width, page.height] : [page.height, page.width]
}

export function pdfSessionPasteBounds(bounds: PdfAnnotationBounds, source: ClipboardFrame, target: ClipboardFrame,
  pasted: number, at?: PdfPoint): PdfAnnotationBounds {
  const projected = projectClipboardBounds(bounds, source, target, at ? 0 : pasted + 1)
  return at ? pdfClipboardObjectBounds(projected, ...at) : projected
}

function projectClipboardBounds(bounds: PdfAnnotationBounds, source: ClipboardFrame, target: ClipboardFrame, steps: number): PdfAnnotationBounds {
  const [w, h] = displaySize(source), [tw, th] = displaySize(target)
  const offset = pdfCssPxToPoints(10 * steps)
  return [(bounds[0] * w + offset) / tw, (bounds[1] * h + offset) / th,
    (bounds[2] * w + offset) / tw, (bounds[3] * h + offset) / th]
}

/** A pointer paste translates the group once; centering every item separately would collapse it. */
export function pdfSessionPasteObjects(entry: PdfSessionClipboard, page: ClipboardFrame, at?: PdfPoint): readonly PdfObjectClipboardData[] {
  const items = entry.data.map(({ object, image }) => ({ image, object: { ...object,
    bounds: projectClipboardBounds(object.bounds, entry.frame, page, at ? 0 : entry.pasted + 1) } }))
  if (!at) return items
  const frames = items.map(item => item.object.bounds)
  const box: PdfAnnotationBounds = [Math.min(...frames.map(b => b[0])), Math.min(...frames.map(b => b[1])),
    Math.max(...frames.map(b => b[2])), Math.max(...frames.map(b => b[3]))]
  const [left, top] = pdfClipboardObjectBounds(box, ...at)
  const dx = left - box[0], dy = top - box[1]
  return items.map(({ object, image }) => {
    const [x1, y1, x2, y2] = object.bounds
    return { image, object: { ...object, bounds: [x1 + dx, y1 + dy, x2 + dx, y2 + dy] as PdfAnnotationBounds } }
  })
}

export interface PdfSessionClipboard {
  readonly sourceId: string
  readonly userId: string
  readonly frame: ClipboardFrame
  readonly data: readonly PdfObjectClipboardData[]
  readonly marker: string
  readonly valid: () => boolean
  readonly lifetime: AbortController
  pasted: number
  mirrored: boolean
}

const sessions = new WeakMap<object, PdfSessionClipboard>()

export function clearPdfSessionClipboard(owner: object, sourceId?: string): void {
  const previous = sessions.get(owner)
  if (!previous || sourceId !== undefined && previous.sourceId !== sourceId) return
  sessions.delete(owner)
  previous.lifetime.abort()
}

export function replacePdfSessionClipboard(owner: object, entry: PdfSessionClipboard): void {
  const previous = sessions.get(owner)
  sessions.set(owner, entry)
  previous?.lifetime.abort()
}

export function pdfSessionClipboard(owner: object, userId: string): PdfSessionClipboard | undefined {
  const entry = sessions.get(owner)
  if (!entry) return
  const valid = entry.userId === userId && entry.valid()
  if (sessions.get(owner) !== entry) return
  if (valid && !entry.lifetime.signal.aborted) return entry
  clearPdfSessionClipboard(owner)
}
