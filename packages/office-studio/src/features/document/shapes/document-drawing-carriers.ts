import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { documentId } from '../model/document-model'
import { documentStoredBlockHosts } from '../model/document-block-host'
import { visitDocumentBlocks } from '../model/document-structural-blocks'

export interface DocumentDrawingCarrierSource { version: 1; partName: string; drawingXml: string }
export type DocumentDrawingCarrierSources = Record<string, DocumentDrawingCarrierSource>
interface CarrierAuthor { metadata?: Record<string, unknown> }
const record = (value: unknown): value is Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value)
const MAXIMUM_BYTES = 32 * 1024 * 1024
const REFERENCE = 'officeDocumentDrawingCarrierId'
function sourceData(value: unknown): value is Record<string, unknown> {
  return record(value) && [Object.prototype, null].includes(Object.getPrototypeOf(value))
    && Reflect.ownKeys(value).every(key => typeof key === 'string'
      && Object.getOwnPropertyDescriptor(value, key)?.enumerable === true
      && 'value' in Object.getOwnPropertyDescriptor(value, key)!)
}

/** Complete native carriers are provenance. This does not grant native replay
 * permission: the writer still verifies its original canonical object proof. */
export function normalizeDocumentDrawingCarrierSources(value: unknown): DocumentDrawingCarrierSources {
  if (value === undefined) return {}
  if (!sourceData(value) || Object.keys(value).length > 10_000) throw new TypeError('原生绘图来源字典无效。')
  let bytes = 0
  const result: DocumentDrawingCarrierSources = {}
  for (const [id, source] of Object.entries(value)) {
    if (!id || id.length > 4096 || id.includes('\0') || !sourceData(source)
      || Object.keys(source).some(key => !['version', 'partName', 'drawingXml'].includes(key)) || source.version !== 1
      || typeof source.partName !== 'string' || !source.partName || source.partName.length > 4096
      || source.partName.includes('\0') || source.partName.split(/[\\/]/u).includes('..')
      || typeof source.drawingXml !== 'string' || !source.drawingXml) throw new TypeError('原生绘图缺少完整载体或部件身份。')
    bytes += (source.drawingXml.length + id.length + source.partName.length) * 2 + 64
    if (bytes > MAXIMUM_BYTES) throw new RangeError('原生绘图来源超过剪贴板与快照预算。')
    Object.defineProperty(result, id, { value: cloneModel(source), enumerable: true, configurable: true, writable: true })
  }
  return result
}

function carrierMetadata(blocks: readonly DocumentBlock[], authors: readonly CarrierAuthor[] = []): Record<string, unknown>[] {
  const result: Record<string, unknown>[] = []
  visitDocumentBlocks(blocks, block => {
    result.push(block.metadata)
    for (const run of block.runs) if (run.metadata) result.push(run.metadata)
  })
  for (const author of authors) if (author.metadata) result.push(author.metadata)
  return result
}
function registry(model: DocumentModel): DocumentDrawingCarrierSources {
  const metadata = model.metadata ?? {}
  const legacy = record(metadata.source) ? metadata.source.documentDrawingCarrierSources : undefined
  return normalizeDocumentDrawingCarrierSources(metadata.documentDrawingCarrierSources ?? legacy)
}

/** Copy only carriers actually referenced by the selected blocks/authors. A
 * mixed group shares one source entry instead of copying XML into every leaf. */
export function documentDrawingCarrierClipboardSources(model: DocumentModel, blocks: readonly DocumentBlock[],
  authors: readonly CarrierAuthor[]): DocumentDrawingCarrierSources {
  const available = registry(model), result: DocumentDrawingCarrierSources = {}
  for (const metadata of carrierMetadata(blocks, authors)) {
    const id = metadata[REFERENCE]
    if (id === undefined) continue
    if (typeof id !== 'string' || !available[id]) throw new TypeError('复制绘图的完整原生来源已缺失。')
    if (!Object.hasOwn(result, id)) Object.defineProperty(result, id, { value: available[id], enumerable: true, configurable: true, writable: true })
  }
  return result
}

/** Rebind copied references into the detached destination transaction. Native
 * XML and its original part stay unchanged, preserving the writer's guard. */
export function copyDocumentDrawingCarrierSources(source: DocumentModel, destination: DocumentModel, blocks: readonly DocumentBlock[],
  authors: readonly CarrierAuthor[]): void {
  const selected = carrierMetadata(blocks, authors), available = registry(source)
  if (!selected.some(metadata => metadata[REFERENCE] !== undefined)) return
  const existing = registry(destination), retained = new Set<string>()
  const destinationAuthors = [...(destination.shapes ?? []), ...(destination.charts ?? []), ...(destination.drawingState?.groups ?? [])]
  for (const metadata of carrierMetadata([...destination.blocks, ...documentStoredBlockHosts(destination).flatMap(host => host.blocks)], destinationAuthors)) {
    const id = metadata[REFERENCE]
    if (typeof id === 'string') retained.add(id)
  }
  const merged: DocumentDrawingCarrierSources = Object.fromEntries(Object.entries(existing).filter(([id]) => retained.has(id)))
  const ids = new Map<string, string>(), replacements: Array<{ metadata: Record<string, unknown>; id: string }> = []
  for (const metadata of selected) {
    const original = metadata[REFERENCE]
    if (original === undefined) continue
    if (typeof original !== 'string' || !available[original]) throw new TypeError('粘贴绘图的完整原生来源已缺失。')
    let id = ids.get(original)
    if (!id) {
      do { id = documentId('drawing-carrier') } while (Object.hasOwn(merged, id))
      ids.set(original, id); Object.defineProperty(merged, id, { value: available[original], enumerable: true, configurable: true, writable: true })
    }
    replacements.push({ metadata, id })
  }
  const checked = normalizeDocumentDrawingCarrierSources(merged)
  for (const replacement of replacements) replacement.metadata[REFERENCE] = replacement.id
  destination.metadata = { ...destination.metadata, documentDrawingCarrierSources: checked }
}
