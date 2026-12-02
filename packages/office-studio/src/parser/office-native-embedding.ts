import type { DocumentModel, WorkbookModel } from '../domain/model'
import { cloneModel } from '../domain/serialization'
import { FEmbedHostSurface, type OfficeEmbedDescriptor, type OfficeEmbedSource } from '../domain/office-embed'
import { OFFICE_EMBEDDED_DOC_INLINE, readOfficeEmbeddedAnchor, type OfficeEmbeddedAnchor } from '../domain/office-embedded-anchor'
import { readOfficeEmbeddedSnapshot } from '../domain/office-embedded-snapshot'
import { documentStoredBlockHosts } from '../features/document/model/document-block-host'
import { visitDocumentBlocks } from '../features/document/model/document-structural-blocks'
import { documentEmbeddedCarriers } from '../features/document/services/document-embedded-carriers'
import { readOfficeEmbedResource, writeOfficeEmbedResource } from '../features/embedding/office-embed-model'
import type { ParseEnvelope } from './contracts'
import { validateEnvelope } from './validation'
import { hydrateNativeOfficeOleAttachments } from '../features/attachments/office-ole-resource'

export const OFFICE_NATIVE_EMBED_SOURCE = 'officeNativeEmbeddedSource'
const object = (value: unknown): Record<string, unknown> | undefined => value !== null && typeof value === 'object'
  && !Array.isArray(value) ? value as Record<string, unknown> : undefined

export function nativeOfficeEmbeddedAnchor(source: Record<string, unknown>, carrierId: string,
  normalize: (envelope: ParseEnvelope) => DocumentModel | WorkbookModel): OfficeEmbeddedAnchor | undefined {
  if (source.childEnvelope === undefined) return undefined
  const prior = readOfficeEmbeddedAnchor(source.anchor)
  // Fresh OLE objects retain their original attachment. Editable child Units
  // are restored only for the separately authored COMMON-10 relationship.
  if (!prior) return undefined
  const envelope = validateEnvelope(source.childEnvelope)
  if (envelope.diagnostics.errors.length) {
    const error = envelope.diagnostics.errors[0]!
    throw new TypeError(`${error.code}: ${error.message}`)
  }
  const childId = prior?.childId ?? crypto.randomUUID()
  const child = normalize({ ...envelope, payload: { ...envelope.payload,
    data: { ...envelope.payload.data, documentId: childId, embeddedUnitId: childId } } })
  child.modified = false
  const snapshot = readOfficeEmbeddedSnapshot({ revision: prior?.snapshot?.revision ?? 0, model: cloneModel(child) }, childId)
  if (!snapshot) throw new RangeError('原生 Office 子文档超过可移植快照预算。')
  const ref: OfficeEmbedSource = { ref: { file: { kind: 'self' }, unit: { selector: childId,
    type: child.kind === 'workbook' ? 'sheet' : 'doc' } }, unitType: child.kind === 'workbook' ? 2 : 1 }
  return { version: 1, embeddingId: prior?.embeddingId ?? `native:${carrierId}`,
    childId, source: ref, interaction: prior?.interaction ?? 'interactive', snapshot,
    ...(prior?.sourceMeta ? { sourceMeta: cloneModel(prior.sourceMeta) } : {}),
    ...(prior?.displayTarget && child.kind === 'workbook' && child.sheets.some(sheet => sheet.id === prior.displayTarget?.subUnitId)
      ? { displayTarget: cloneModel(prior.displayTarget) } : {}),
    originalSnapshot: cloneModel(prior?.originalSnapshot ?? snapshot) }
}

/** The parser supplies a declared child envelope. Normalization and native
 * output continue through the existing Office engines, under their budgets. */
export function hydrateNativeDocumentOfficeEmbeds(model: DocumentModel,
  normalize: (envelope: ParseEnvelope) => DocumentModel | WorkbookModel): void {
  const hosts = [{ blocks: model.blocks }, ...documentStoredBlockHosts(model)]
  for (const { blocks } of hosts) visitDocumentBlocks(blocks, block => {
    for (const run of block.runs) {
      const source = object(run.metadata?.[OFFICE_NATIVE_EMBED_SOURCE])
      if (!source || source.version !== 1 || run.text !== '\uFFFC') continue
      if (source.childEnvelope !== undefined) {
        try {
          const anchor = nativeOfficeEmbeddedAnchor(source, run.id, normalize)
          if (anchor) (run.metadata ??= {})[OFFICE_EMBEDDED_DOC_INLINE] = anchor
        } catch (error) {
          source.projectionDiagnostic = error instanceof Error ? error.message : String(error)
          ;(model.diagnostics ??= []).push({ code: 'OFFICE_NATIVE_EMBED_UNPROJECTED', severity: 'warning',
            message: `嵌入对象 ${run.id} 保留原始资源：${source.projectionDiagnostic}` })
        }
      }
      // Keep the native object and full relationship closure once. The parser
      // import DTO must not become a second copy of the child snapshot.
      delete source.childEnvelope
      delete source.anchor
      const reference = object(object(run.metadata?.source)?.documentImageRef)
      if (reference) {
        const metadata = object(reference.metadata)
        if (metadata) delete metadata[OFFICE_NATIVE_EMBED_SOURCE]
      }
    }
  })
  const resource = readOfficeEmbedResource(model)
  for (const carrier of documentEmbeddedCarriers(model)) {
    const anchor = carrier.anchor
    if (!anchor.source) continue
    const descriptor: OfficeEmbedDescriptor = { embedId: anchor.embeddingId, hostUnitId: model.id!, hostType: 1,
      entry: FEmbedHostSurface.DocBlock, hostAnchorId: carrier.hostAnchorId, source: cloneModel(anchor.source),
      childType: anchor.source.unitType, mode: anchor.interaction ?? 'interactive', lifecycle: 'active',
      ...(anchor.displayTarget ? { displayTarget: cloneModel(anchor.displayTarget) } : {}),
      ...(anchor.sourceMeta ? { sourceMeta: cloneModel(anchor.sourceMeta) } : {}) }
    const existing = resource.embeds[descriptor.embedId]
    if (existing && existing.hostAnchorId !== descriptor.hostAnchorId) throw new TypeError('原生嵌入对象标识被多个宿主共享。')
    resource.embeds[descriptor.embedId] = descriptor
  }
  if (Object.keys(resource.embeds).length) writeOfficeEmbedResource(model, resource)
  hydrateNativeOfficeOleAttachments(model)
}
