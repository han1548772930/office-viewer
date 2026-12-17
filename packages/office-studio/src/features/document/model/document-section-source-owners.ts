import { DocBlockType } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentModel } from '../../../domain/model'

const array = (value: unknown): unknown[] => Array.isArray(value) ? value : []
const text = (value: unknown, fallback = ''): string => typeof value === 'string' ? value : fallback
const record = (value: unknown): Record<string, unknown> => value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}

/** The native reader names each break after the section's starting body
 * node. Unattached sections must leave a hole instead of shifting all later
 * headers, columns, notes and grids onto the previous owner's block. */
export function parsedSectionMarkers(data: Record<string, unknown>, blocks: DocumentBlock[], legacy?: DocumentModel) {
  const layout = array(data.sectionLayout), documentId = text(data.documentId)
  const markers = blocks.filter(block => block.type === DocBlockType.SectionBreak)
  const bySource = new Map<string, DocumentBlock | undefined>(), byId = new Map<string, DocumentBlock | undefined>()
  for (const marker of markers) {
    const sourceId = text(record(marker.metadata.source).id) || marker.id
    bySource.set(sourceId, bySource.has(sourceId) ? undefined : marker)
    byId.set(marker.id, byId.has(marker.id) ? undefined : marker)
  }
  const owners = legacy?.metadata?.officeSectionLayoutOwners
  const saved = record(owners), ids = array(saved.ids)
  const declared = layout.slice(1).map(value => {
    const node = record(value).startNodeIndex
    return documentId && typeof node === 'number' && Number.isSafeInteger(node) && node > 0
      ? `${documentId}-section-break-${node}` : undefined
  })
  const nativePrefix = `${documentId}-section-break-`
  const native = !!documentId && [...bySource.keys()].some(id => id.startsWith(nativePrefix)
    && /^\d+$/.test(id.slice(nativePrefix.length)))
  const original = legacy && owners === undefined ? array(data.blocks).map(record).filter(block => {
    const story = text(record(array(block.sourceRefs)[0]).story, 'body')
    return story === 'body' && !!(record(record(block.details).sectionBreak).type ?? record(block.sectionBreak).type)
  }) : []
  const used = new Set<string>(), duplicates = new Set<string>()
  const resolved = declared.map((id, index) => {
    let marker: DocumentBlock | undefined
    if (owners !== undefined) {
      if (saved.version !== 1 || ids.length !== layout.length || ids[0] !== 'first') return undefined
      marker = byId.get(text(ids[index + 1]))
    } else if (native) marker = id ? bySource.get(id) : undefined
    else if (legacy) {
      if (original.length === declared.length) marker = bySource.get(text(original[index]?.id))
    } else if (markers.length === declared.length) marker = markers[index]
    if (!marker || marker.id === 'first') return undefined
    if (used.has(marker.id)) duplicates.add(marker.id)
    used.add(marker.id)
    return marker
  })
  return resolved.map(marker => marker && !duplicates.has(marker.id) ? marker : undefined)
}

/** Bind pre-index snapshots while the original public descriptors still exist.
 * Ambiguous or missing native identities remain unbound, including after undo. */
export function documentSectionSourceOwners(model: DocumentModel): Record<string, unknown> {
  const current = model.metadata?.officeSectionLayoutOwners
  if (current !== undefined) return record(current)
  const source = record(model.metadata?.source), layout = array(source.sectionLayout)
  if (!layout.length) return {}
  const markers = parsedSectionMarkers(source, model.blocks, model)
  return { version: 1, ids: ['first', ...markers.map(marker => marker?.id ?? null)] }
}
