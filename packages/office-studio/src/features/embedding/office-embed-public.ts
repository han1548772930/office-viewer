import type { WorkbookModel } from '../../domain/model'
import { cloneModel } from '../../domain/serialization'
import { FEmbedHostSurface, OFFICE_EMBED_PUBLIC_RESOURCE, type OfficeEmbedDescriptor } from '../../domain/office-embed'
import { OFFICE_EMBEDDED_DOC_BLOCK, OFFICE_EMBEDDED_DOC_INLINE, OFFICE_EMBEDDED_SHEET_TAB, OFFICE_EMBEDDED_SHEET_DRAWING, readOfficeEmbeddedAnchor } from '../../domain/office-embedded-anchor'
import { readOfficeEmbedResource, publicOfficeEmbedResource } from './office-embed-model'
import { normalizeOfficeResourceRef } from './office-resource-ref'
import type { OfficeEmbedHostModel } from './office-embed-model'
import { writeOfficeOlePublicResources } from '../attachments/office-ole-resource'

export const OFFICE_EMBED_PUBLIC_SHEET_TAB = 'UNIVER_EMBED_SHEETS_TAB'
function record(value: unknown): Record<string, unknown> {
  return value && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
}
function anchor(descriptor: OfficeEmbedDescriptor, prior?: unknown) {
  const previous = readOfficeEmbeddedAnchor(prior)
  const snapshot = previous?.embeddingId === descriptor.embedId && previous.source
    && JSON.stringify(normalizeOfficeResourceRef(previous.source.ref)) === JSON.stringify(normalizeOfficeResourceRef(descriptor.source.ref))
    && previous.source.unitType === descriptor.childType ? previous.snapshot : undefined
  return { version: 1, embeddingId: descriptor.embedId, childId: normalizeOfficeResourceRef(descriptor.source.ref).unit.selector,
    source: cloneModel(descriptor.source), interaction: descriptor.mode ?? 'interactive',
    ...(descriptor.displayTarget ? { displayTarget: cloneModel(descriptor.displayTarget) } : {}),
    ...(descriptor.sourceMeta ? { sourceMeta: cloneModel(descriptor.sourceMeta) } : {}),
    ...(snapshot ? { snapshot: cloneModel(snapshot), childId: snapshot.model.id,
      ...(previous?.originalSnapshot ? { originalSnapshot: cloneModel(previous.originalSnapshot) } : {}) } : {}) }
}
/** Fixed public customBlock/tab markers are hydrated before the body decoder.
 * They use the same descriptor as local metadata and never trigger loading. */
export function hydrateOfficeEmbedPublicDocument(input: Record<string, unknown>, model: OfficeEmbedHostModel): Record<string, unknown> {
  const embeds = Object.values(readOfficeEmbedResource(model).embeds).filter(value => value.lifecycle !== 'soft-deleted' && value.entry === FEmbedHostSurface.DocBlock)
  if (!embeds.length || !Array.isArray(record(input.body).customBlocks)) return input
  const next = cloneModel(input), body = record(next.body), blocks = body.customBlocks as Array<Record<string, unknown>>
  for (const descriptor of embeds) {
    const block = blocks.find(value => value.blockId === descriptor.hostAnchorId
      || record(value.officeStudio).runId === descriptor.hostAnchorId)
    if (!block) continue
    const extension = record(block.officeStudio)
    const key = extension.imageAtom === true ? OFFICE_EMBEDDED_DOC_INLINE : OFFICE_EMBEDDED_DOC_BLOCK
    block.officeStudio = { ...extension, version: 1, metadata: { ...record(extension.metadata), [key]: anchor(descriptor, record(extension.metadata)[key]) } }
  }
  return next
}
export function hydrateOfficeEmbedWorkbook(model: WorkbookModel, publicSheets?: unknown): void {
  const sheets = record(publicSheets)
  for (const descriptor of Object.values(readOfficeEmbedResource(model).embeds)) {
    if (descriptor.lifecycle === 'soft-deleted') continue
    if (descriptor.entry === FEmbedHostSurface.SheetTab) {
      const sheet = model.sheets.find(value => value.id === descriptor.hostAnchorId)
      if (!sheet) continue
      const custom = record(record(record(sheets[sheet.id]).custom)[OFFICE_EMBED_PUBLIC_SHEET_TAB])
      if (Object.keys(custom).length && (custom.version !== 1 || custom.embedId !== descriptor.embedId || custom.hostAnchorId !== descriptor.hostAnchorId
        || custom.childType !== undefined && custom.childType !== descriptor.childType)) throw new TypeError('工作表嵌入标记与宿主资源不一致。')
      sheet.metadata = { ...sheet.metadata, [OFFICE_EMBEDDED_SHEET_TAB]: anchor(descriptor, sheet.metadata?.[OFFICE_EMBEDDED_SHEET_TAB]) }
    } else if (descriptor.entry === FEmbedHostSurface.SheetFloating) {
      const shape = model.sheets.flatMap(value => value.shapes ?? []).find(value => value.id === descriptor.hostAnchorId)
      if (shape) shape.metadata = { ...shape.metadata, [OFFICE_EMBEDDED_SHEET_DRAWING]: anchor(descriptor, shape.metadata?.[OFFICE_EMBEDDED_SHEET_DRAWING]) }
    }
  }
}
export function writeOfficeEmbedPublicResources(model: OfficeEmbedHostModel, prior: unknown = []): Array<{ name: string; data: string }> {
  if (!Array.isArray(prior) || !prior.every((value: unknown): value is { name: string; data: string } =>
    !!value && typeof value === 'object' && typeof Reflect.get(value, 'name') === 'string' && typeof Reflect.get(value, 'data') === 'string')) {
    throw new TypeError('公开资源须为带名称和字符串数据的数组。')
  }
  const resource = publicOfficeEmbedResource(model)
  return writeOfficeOlePublicResources(model, [...prior.filter(value => value.name !== OFFICE_EMBED_PUBLIC_RESOURCE), ...(resource ? [resource] : [])])
}
export function writeOfficeEmbedPublicWorkbookTabs(model: WorkbookModel, sheets: Record<string, Record<string, unknown>>): void {
  for (const descriptor of Object.values(readOfficeEmbedResource(model).embeds)) {
    if (descriptor.entry !== FEmbedHostSurface.SheetTab || descriptor.lifecycle === 'soft-deleted') continue
    const sheet = sheets[descriptor.hostAnchorId]
    if (sheet) sheet.custom = { ...record(sheet.custom), [OFFICE_EMBED_PUBLIC_SHEET_TAB]: { version: 1, embedId: descriptor.embedId,
      hostAnchorId: descriptor.hostAnchorId, childType: descriptor.childType } }
  }
}
