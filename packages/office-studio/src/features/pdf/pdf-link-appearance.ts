import type { PdfPage } from './pdf-page-plan.ts'
import type { NativePdfLink, NativePdfWritePage } from './pdf-native-client.ts'
import { pdfLinkBounds, pdfLinkPositionBounds, rotatedLinkRectangle, type PdfLinkBounds } from './pdf-link-model.ts'

export interface PdfLinkTransformPreview {
  readonly linkId: string
  readonly x: number
  readonly y: number
}

export function pdfLinkTranslation(original: PdfLinkBounds, next: PdfLinkBounds): readonly [number, number] | undefined {
  const dx = next[0] - original[0], dy = next[1] - original[1]
  return Math.abs(dx) > 1e-12 || Math.abs(dy) > 1e-12 ? [dx, dy] : undefined
}

/** A temporary single page has no destination page tree. Only move or remove
 * existing annotation appearances. New links have a zero border and no AP. */
export function pdfLinkAppearancePlan(page: PdfPage, source: readonly NativePdfLink[], preview?: PdfLinkTransformPreview, backdrop = false):
  Pick<NativePdfWritePage, 'links' | 'removeLinkOrdinals'> {
  if (!preview && !page.removedLinks?.length) return {}
  const edits = new Map(page.links?.map(link => [link.id, link] as const))
  const removed = new Set(page.removedLinks)
  const links: NonNullable<NativePdfWritePage['links']>[number][] = [], removeLinkOrdinals: number[] = []
  let found = false
  for (const original of source) {
    const id = original.id, edit = edits.get(id)
    if (!edit && removed.has(id)) { removeLinkOrdinals.push(original.ordinal); continue }
    let bounds = edit?.bounds ?? original.bounds
    if (preview && preview.linkId === id) {
      found = true
      bounds = pdfLinkPositionBounds(original.bounds, bounds, page.rotation, preview, original.unclippedBounds)
      if (backdrop) { removeLinkOrdinals.push(original.ordinal); continue }
    }
    const translation = pdfLinkTranslation(original.bounds, bounds)
    if (translation) links.push({ id, bounds, translation, replaceOrdinal: original.ordinal, target: { kind: 'original' } })
  }
  if (preview && !found) {
    const authored = edits.get(preview.linkId)
    if (!authored) throw new RangeError('PDF link preview target was not found.')
    pdfLinkBounds({ ...rotatedLinkRectangle(authored.bounds, page.rotation), x: preview.x, y: preview.y }, page.rotation)
  }
  return { ...(links.length && { links }), ...(removeLinkOrdinals.length && { removeLinkOrdinals }) }
}
