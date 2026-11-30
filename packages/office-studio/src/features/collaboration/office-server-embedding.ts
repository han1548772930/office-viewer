import { OfficeServerError, syncIdentity, syncInteger, syncRecord, type SyncRecord } from './office-server-protocol'

export interface OfficeServerEmbedding {
  embeddingId: string
  childId: string
  mode: 'reference' | 'snapshot'
  childRevision?: number
}
export type OfficeServerResolvedEmbedding = OfficeServerEmbedding & { snapshot?: SyncRecord }

export const OFFICE_EMBEDDED_SHEET_TAB = 'officeEmbeddedSheetTab'
export const OFFICE_EMBEDDED_SHEET_DRAWING = 'officeEmbeddedSheetDrawing'
export const OFFICE_EMBEDDED_DOC_BLOCK = 'officeEmbeddedDocBlock'

export interface OfficeEmbeddedAnchor {
  version: 1
  embeddingId: string
  childId: string
  parentUnitId?: string
}
export type OfficeEmbeddedSheetTab = OfficeEmbeddedAnchor

export function readOfficeEmbeddedAnchor(value: unknown): OfficeEmbeddedAnchor | undefined {
  if (!value || typeof value !== 'object' || Array.isArray(value)) return undefined
  const { version, embeddingId, childId, parentUnitId } = value as Partial<OfficeEmbeddedAnchor>
  if (version !== 1 || typeof embeddingId !== 'string' || typeof childId !== 'string'
    || parentUnitId !== undefined && typeof parentUnitId !== 'string') return undefined
  try { return { version, embeddingId: syncIdentity(embeddingId), childId: syncIdentity(childId),
    ...(parentUnitId === undefined ? {} : { parentUnitId: syncIdentity(parentUnitId) }) } }
  catch (error) { if (error instanceof OfficeServerError) return undefined; throw error }
}

export function readOfficeEmbeddedSheetTab(metadata?: Record<string, unknown>): OfficeEmbeddedSheetTab | undefined {
  return readOfficeEmbeddedAnchor(metadata?.[OFFICE_EMBEDDED_SHEET_TAB])
}

export function readOfficeEmbeddedSheetDrawing(metadata?: Record<string, unknown>): OfficeEmbeddedAnchor | undefined {
  return readOfficeEmbeddedAnchor(metadata?.[OFFICE_EMBEDDED_SHEET_DRAWING])
}

export function readOfficeEmbeddedDocBlock(metadata?: Record<string, unknown>): OfficeEmbeddedAnchor | undefined {
  return readOfficeEmbeddedAnchor(metadata?.[OFFICE_EMBEDDED_DOC_BLOCK])
}

export function decodeOfficeServerEmbedding(value: unknown, requireSnapshot = false): OfficeServerResolvedEmbedding {
  syncRecord(value, '嵌入文档')
  const embeddingId = syncIdentity(value.embeddingId, '嵌入标识')
  const childId = syncIdentity(value.childId, '来源文档标识')
  if (value.mode === 'reference') return { embeddingId, childId, mode: 'reference' }
  if (value.mode !== 'snapshot') throw new OfficeServerError('PROTOCOL_INVALID', '未知的嵌入方式。')
  const childRevision = syncInteger(value.childRevision, '嵌入来源版本')
  if (!requireSnapshot) return { embeddingId, childId, mode: 'snapshot', childRevision }
  syncRecord(value.snapshot, '嵌入快照')
  if (value.snapshot.id !== childId || value.snapshot.kind !== 'workbook' && value.snapshot.kind !== 'document') {
    throw new OfficeServerError('PROTOCOL_INVALID', '嵌入快照与来源文档不一致。')
  }
  return { embeddingId, childId, mode: 'snapshot', childRevision, snapshot: value.snapshot }
}
