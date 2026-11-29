import type { DocumentModel } from '../domain/model.ts'
import type { DocumentCommand } from '../features/document/commands/document-commands.ts'
import type { DocumentAuxiliaryBlockHost } from '../features/document/model/document-block-host.ts'
import { documentBlockHostId } from '../features/document/model/document-block-host.ts'
import { resolveDocumentBlockHost } from '../features/document/services/document-block-host.ts'
import type { DocumentEditorCommandRequest } from './document-editor-commands.ts'
import { resolveDocumentSegmentHost } from './document-segments.ts'
import { assertDocumentWatermarkJson } from '../features/document/watermark/document-watermark-model.ts'
import { DOCUMENT_TABLE_COMMAND_IDS } from '../features/document/commands/table-command-types.ts'

export type DocumentTableInsertionCommand = Extract<DocumentCommand, { id: 'doc.command.insert-table' | 'doc.command.create-table' }>
export function isDocumentTableInsertion(commandId: string): boolean { return commandId === 'doc.command.insert-table' || commandId === 'doc.command.create-table' }
export function isDocumentTableMutation(commandId: string): boolean {
  return isDocumentTableInsertion(commandId) || DOCUMENT_TABLE_COMMAND_IDS.some(id => id === commandId)
}
/** Inspect all descriptors before reading a supplied command, host or segment. */
export function assertDocumentTableRequestData(value: unknown): void {
  try { assertDocumentWatermarkJson(value, true, 32 * 1024 * 1024) }
  catch (cause) { throw new TypeError('文档表格命令必须是有限、无环的普通数据，不能包含访问器、隐藏字段或数组空洞。', { cause }) }
}
export function documentTableInsertionHost(model: DocumentModel, command: DocumentTableInsertionCommand,
  selectionHost?: DocumentAuxiliaryBlockHost | null): DocumentAuxiliaryBlockHost | undefined {
  if (command.segmentId === undefined) return command.host
  if (typeof command.segmentId !== 'string') throw new TypeError('文档表格内容区标识必须是字符串。')
  const target = resolveDocumentSegmentHost(model, command.segmentId)
  const identity = (host: DocumentAuxiliaryBlockHost | undefined) => host ? documentBlockHostId(resolveDocumentBlockHost(model, host).sourceHost) : ''
  const expected = identity(target)
  if (command.host && identity(command.host) !== expected || selectionHost !== undefined && identity(selectionHost ?? undefined) !== expected) {
    throw new RangeError('文档表格的内容区标识、命令宿主与选区宿主不一致。')
  }
  return command.host ?? target
}
export function resolveDocumentTableEditorRequest(model: DocumentModel, request: DocumentEditorCommandRequest): DocumentEditorCommandRequest {
  if (!isDocumentTableInsertion(request.command.id)) return request
  assertDocumentTableRequestData(request)
  const command = request.command as DocumentTableInsertionCommand
  const host = documentTableInsertionHost(model, command, request.selectionHost)
  return { ...request, command: host ? { ...command, host } : command,
    ...(command.segmentId === undefined ? {} : { selectionHost: request.selectionHost ?? host ?? null }) }
}
