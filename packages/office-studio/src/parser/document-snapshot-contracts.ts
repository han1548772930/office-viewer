import type { DocumentModel } from '../domain/model'
import type { WasmTaskControl, WasmTaskMetrics } from '../platform/wasm/task-protocol'
import { isWasmRecord } from '../platform/wasm/task-protocol'
import type { ParseProgress, RawParserError } from './contracts'

export interface DocumentSnapshotRequest {
  type: 'normalize-document-snapshot'
  context: WasmTaskControl
  bytes: ArrayBuffer
  moduleUrl: string
}
export type DocumentSnapshotResponse =
  | { type: 'success'; context: WasmTaskControl; snapshot: DocumentModel; migratedSections: number; metrics: WasmTaskMetrics }
  | { type: 'progress'; context: WasmTaskControl; progress: ParseProgress }
  | { type: 'error'; context: WasmTaskControl; error: RawParserError }
  | { type: 'protocol-error'; error: RawParserError }

/** Validate the root of an existing internal model. The regular model/services
 * still validate its content and resources before publication. */
export function isInternalDocumentSnapshot(value: unknown): value is DocumentModel {
  if (!isWasmRecord(value)) return false
  const page = value.page
  return value.kind === 'document' && Array.isArray(value.blocks)
    && typeof value.modified === 'boolean' && typeof value.wordCount === 'number' && Number.isFinite(value.wordCount) && value.wordCount >= 0
    && typeof value.name === 'string' && isWasmRecord(page)
    && ['width', 'height', 'marginTop', 'marginBottom', 'marginLeft', 'marginRight'].every(key =>
      typeof page[key] === 'number' && Number.isFinite(page[key]) && Number(page[key]) >= (key === 'width' || key === 'height' ? 1 : 0))
    && value.blocks.every(block => isWasmRecord(block) && typeof block.id === 'string' && typeof block.type === 'string'
      && Array.isArray(block.runs) && isWasmRecord(block.style) && isWasmRecord(block.metadata))
}
