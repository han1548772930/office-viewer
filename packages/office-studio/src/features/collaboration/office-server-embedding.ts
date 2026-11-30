import { OfficeServerError, syncIdentity, syncInteger, syncRecord, type SyncRecord } from './office-server-protocol'
export { OFFICE_EMBEDDED_SHEET_TAB, OFFICE_EMBEDDED_SHEET_DRAWING, OFFICE_EMBEDDED_DOC_BLOCK,
  readOfficeEmbeddedAnchor, readOfficeEmbeddedSheetTab, readOfficeEmbeddedSheetDrawing, readOfficeEmbeddedDocBlock,
  type OfficeEmbeddedAnchor, type OfficeEmbeddedSheetTab, type OfficeEmbeddedSheetTarget } from '../../domain/office-embedded-anchor'

export interface OfficeServerEmbedding {
  embeddingId: string
  childId: string
  mode: 'reference' | 'snapshot'
  childRevision?: number
}
export type OfficeServerResolvedEmbedding = OfficeServerEmbedding & { snapshot?: SyncRecord }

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
