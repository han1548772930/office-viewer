import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { OFFICE_EMBEDDED_DOC_BLOCK, readOfficeEmbeddedDocBlock, type OfficeEmbeddedAnchor } from '../../../domain/office-embedded-anchor'
import { findDocumentBlock } from '../model/document-model'
import { documentBlockHostId, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { documentModelForBlockHost } from '../services/document-block-host'
import { documentEmbeddedCarriers } from '../services/document-embedded-carriers'
import { documentImageAtom } from '../images/document-image-atom'
import { permissionTargetsForBlock, resolveDocumentPermission, type DocumentPermissionContext } from '../permissions/document-permissions'
import type { DocumentLayout, LayoutLine, LayoutRect } from './document-layout-types'

/** The child has its own viewport; the host reserves one indivisible flow box. */
export const DEFAULT_DOCUMENT_EMBEDDED_HEIGHT = 360
export const DOCUMENT_EMBEDDED_LAYOUT = 'officeEmbeddedDocLayout'

/** Geometry reads only anchor identities. Snapshot validation stays at the
 * viewer boundary, so paragraph preflight does not repeatedly decode a child. */
export function documentEmbeddedBlockHeight(block: DocumentBlock, maximumHeight = Number.MAX_SAFE_INTEGER): number | undefined {
  const anchor = block.metadata[OFFICE_EMBEDDED_DOC_BLOCK]
  if (!anchor || typeof anchor !== 'object' || Array.isArray(anchor)
    || Reflect.get(anchor, 'version') !== 1
    || typeof Reflect.get(anchor, 'embeddingId') !== 'string' || !Reflect.get(anchor, 'embeddingId').trim()
    || typeof Reflect.get(anchor, 'childId') !== 'string' || !Reflect.get(anchor, 'childId').trim()) return undefined
  const options = block.metadata[DOCUMENT_EMBEDDED_LAYOUT]
  const requested = options && typeof options === 'object' ? Reflect.get(options, 'height') : undefined
  const height = typeof requested === 'number' && Number.isFinite(requested) && requested >= 96 && requested <= 2048
    ? requested : DEFAULT_DOCUMENT_EMBEDDED_HEIGHT
  return Math.max(1, Math.min(height, maximumHeight))
}

export interface DocumentEmbeddedLayoutFrame {
  key: string
  blockId: string
  hostAnchorId?: string
  inline?: boolean
  anchor: OfficeEmbeddedAnchor
  rectangle: LayoutRect
  clip: LayoutRect
  page: number
  host?: DocumentAuxiliaryBlockHost
}

export interface DocumentEmbeddedViewportFrame {
  frame: DocumentEmbeddedLayoutFrame
  clip: LayoutRect
  content: LayoutRect
  scale: number
}

function intersection(left: LayoutRect, right: LayoutRect): LayoutRect {
  const x = Math.max(left.x, right.x), y = Math.max(left.y, right.y)
  return { x, y, width: Math.max(0, Math.min(left.x + left.width, right.x + right.width) - x),
    height: Math.max(0, Math.min(left.y + left.height, right.y + right.height) - y) }
}

/** Preserve the full child viewport while clipping its physical-page and
 * screen projection. No child model or editor is created for an invisible box. */
export function documentEmbeddedViewportFrames(frames: readonly DocumentEmbeddedLayoutFrame[],
  viewport: { width: number; height: number; zoom: number }, offset: { x: number; y: number }): DocumentEmbeddedViewportFrame[] {
  const scale = viewport.zoom / 100
  if (!Number.isFinite(scale) || scale <= 0 || viewport.width <= 0 || viewport.height <= 0) return []
  const screen = { x: 0, y: 0, width: viewport.width, height: viewport.height }
  return frames.flatMap(frame => {
    const projected = { x: offset.x + frame.clip.x * scale, y: offset.y + frame.clip.y * scale,
      width: frame.clip.width * scale, height: frame.clip.height * scale }
    const clip = intersection(projected, screen)
    if (!clip.width || !clip.height) return []
    return [{ frame, clip, scale, content: { x: offset.x + frame.rectangle.x * scale - clip.x,
      y: offset.y + frame.rectangle.y * scale - clip.y, width: frame.rectangle.width, height: frame.rectangle.height } }]
  })
}

/** Body, nested tables and auxiliary stories all use their published line
 * positions, including clipping and repeated physical-page instances. */
export function documentEmbeddedLayoutFrames(model: DocumentModel, layout: DocumentLayout,
  permission?: DocumentPermissionContext): DocumentEmbeddedLayoutFrame[] {
  const frames: DocumentEmbeddedLayoutFrame[] = [], seen = new Set<string>()
  const hostModels = new Map<string, DocumentModel>()
  const lines: LayoutLine[] = [...layout.lines, ...(layout.auxiliaryContent ?? []).flatMap(content => content.lines),
    ...(layout.noteDecorations ?? []).flatMap(content => content.lines)]
  for (const line of lines) {
    if (!line.embedded) continue
    const hostKey = line.host ? documentBlockHostId(line.host) : 'body'
    let source = model
    if (line.host) {
      const cached = hostModels.get(hostKey)
      if (cached) source = cached
      else {
        try { source = documentModelForBlockHost(model, line.host); hostModels.set(hostKey, source) }
        catch { continue }
      }
    }
    const blockId = line.target.cellBlockId ?? line.target.blockId
    const block = findDocumentBlock(source, blockId)
    const anchor = block && readOfficeEmbeddedDocBlock(block.metadata)
    if (!anchor || permission && !resolveDocumentPermission(model.permissionRules ?? [], permission, 'view',
      permissionTargetsForBlock(source, blockId)).allowed) continue
    const page = layout.pages[line.page]
    if (!page) continue
    const rectangle = { x: line.x, y: line.y, width: line.width, height: line.height }
    const clip = intersection(rectangle, line.clip ? intersection(page, line.clip) : page)
    if (!clip.width || !clip.height) continue
    // Position changes update the clip without replacing the live child and
    // its history. Repeated page/column instances still have separate hosts.
    const key = JSON.stringify([hostKey, blockId, line.page, line.sectionId ?? page.sectionId,
      line.sectionFragment ?? 0, line.column ?? 0])
    if (seen.has(key)) continue
    seen.add(key)
    frames.push({ key, blockId, anchor, rectangle, clip, page: line.page, ...(line.host ? { host: line.host } : {}) })
  }
  const carriers = documentEmbeddedCarriers(model).filter(carrier => carrier.run)
  const images = [...layout.images, ...(layout.auxiliaryContent ?? []).flatMap(content => content.images),
    ...(layout.noteDecorations ?? []).flatMap(content => content.images)]
  for (const image of images) {
    const hostKey = image.host ? documentBlockHostId(image.host) : 'body'
    const carrier = carriers.find(carrier => (carrier.host ? documentBlockHostId(carrier.host) : 'body') === hostKey
      && carrier.run && documentImageAtom(carrier.run)?.imageId === image.blockId)
    if (!carrier) continue
    const source = image.host ? documentModelForBlockHost(model, image.host) : model
    if (permission && !resolveDocumentPermission(model.permissionRules ?? [], permission, 'view',
      permissionTargetsForBlock(source, carrier.block.id)).allowed) continue
    const page = layout.pages[image.page]
    if (!page) continue
    const rectangle = { x: image.x, y: image.y, width: image.width, height: image.height }
    const clip = intersection(rectangle, image.clip ? intersection(page, image.clip) : page)
    if (!clip.width || !clip.height) continue
    const key = JSON.stringify([hostKey, carrier.hostAnchorId, image.page, image.sectionId ?? page.sectionId,
      image.sectionFragment ?? 0, image.column ?? 0])
    if (seen.has(key)) continue
    seen.add(key)
    frames.push({ key, blockId: carrier.block.id, hostAnchorId: carrier.hostAnchorId, inline: true,
      anchor: carrier.anchor, rectangle, clip, page: image.page, ...(image.host ? { host: image.host } : {}) })
  }
  return frames
}
