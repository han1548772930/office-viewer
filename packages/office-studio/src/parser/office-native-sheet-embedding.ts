import type { DocumentModel, WorkbookModel } from '../domain/model'
import { cloneModel } from '../domain/serialization'
import { FEmbedHostSurface, type OfficeEmbedDescriptor } from '../domain/office-embed'
import { OFFICE_EMBEDDED_SHEET_DRAWING, readOfficeEmbeddedSheetDrawing } from '../domain/office-embedded-anchor'
import { readOfficeEmbedResource, writeOfficeEmbedResource } from '../features/embedding/office-embed-model'
import { hydrateNativeOfficeOleAttachments } from '../features/attachments/office-ole-resource'
import type { ParseEnvelope } from './contracts'
import { nativeOfficeEmbeddedAnchor, OFFICE_NATIVE_EMBED_SOURCE } from './office-native-embedding'

const object = (value: unknown): Record<string, unknown> | undefined => value !== null && typeof value === 'object'
  && !Array.isArray(value) ? value as Record<string, unknown> : undefined

/** The native worksheet relationship keeps its real drawing carrier. A child
 * is normalized by the existing Office engines, never by a second editor. */
export function hydrateNativeSheetOfficeEmbeds(model: WorkbookModel,
  normalize: (envelope: ParseEnvelope) => DocumentModel | WorkbookModel): void {
  for (const sheet of model.sheets) {
    const rawShapes = object(sheet.metadata?.source)?.shapes
    const rawById = new Map(Array.isArray(rawShapes) ? rawShapes.flatMap(value => {
      const raw = object(value)
      return raw && typeof raw.id === 'string' ? [[raw.id, raw] as const] : []
    }) : [])
    for (const shape of sheet.shapes ?? []) {
      const source = object(shape.metadata?.[OFFICE_NATIVE_EMBED_SOURCE])
      if (!source || source.version !== 1) continue
      if (source.childEnvelope !== undefined) {
        try {
          const anchor = nativeOfficeEmbeddedAnchor(source, shape.id, normalize)
          if (anchor) (shape.metadata ??= {})[OFFICE_EMBEDDED_SHEET_DRAWING] = anchor
        } catch (error) {
          source.projectionDiagnostic = error instanceof Error ? error.message : String(error)
          ;(model.diagnostics ??= []).push({ code: 'OFFICE_NATIVE_EMBED_UNPROJECTED', severity: 'warning',
            message: `工作表 ${sheet.name} 的嵌入对象 ${shape.id} 保留原始资源：${source.projectionDiagnostic}` })
        }
      }
      // The canonical shape owns objectXml, the dependency package and any
      // diagnostic. Import-only DTOs must not retain a second child snapshot.
      delete source.childEnvelope
      delete source.anchor
      const rawMetadata = object(rawById.get(shape.id)?.metadata)
      if (rawMetadata && rawMetadata !== shape.metadata && rawMetadata[OFFICE_NATIVE_EMBED_SOURCE] !== source) {
        delete rawMetadata[OFFICE_NATIVE_EMBED_SOURCE]
      }
    }
  }
  const resource = readOfficeEmbedResource(model), owners = new Set<string>(), hostCounts = new Map<string, number>()
  for (const sheet of model.sheets) for (const shape of sheet.shapes ?? []) {
    hostCounts.set(shape.id, (hostCounts.get(shape.id) ?? 0) + 1)
  }
  for (const sheet of model.sheets) for (const shape of sheet.shapes ?? []) {
    const anchor = readOfficeEmbeddedSheetDrawing(shape.metadata)
    if (!anchor?.source) continue
    if (owners.has(anchor.embeddingId) || hostCounts.get(shape.id) !== 1) {
      throw new TypeError('原生嵌入对象或绘图宿主标识被多个工作表对象共享。')
    }
    owners.add(anchor.embeddingId)
    const descriptor: OfficeEmbedDescriptor = { embedId: anchor.embeddingId, hostUnitId: model.id!, hostType: 2,
      entry: FEmbedHostSurface.SheetFloating, hostAnchorId: shape.id, source: cloneModel(anchor.source),
      childType: anchor.source.unitType, mode: anchor.interaction ?? 'interactive', lifecycle: 'active',
      ...(anchor.displayTarget ? { displayTarget: cloneModel(anchor.displayTarget) } : {}),
      ...(anchor.sourceMeta ? { sourceMeta: cloneModel(anchor.sourceMeta) } : {}) }
    const existing = resource.embeds[descriptor.embedId]
    if (existing && (existing.hostAnchorId !== descriptor.hostAnchorId || existing.entry !== descriptor.entry)) {
      throw new TypeError('原生嵌入对象与已有宿主关系冲突。')
    }
    resource.embeds[descriptor.embedId] = descriptor
  }
  if (Object.keys(resource.embeds).length) writeOfficeEmbedResource(model, resource)
  hydrateNativeOfficeOleAttachments(model)
}
