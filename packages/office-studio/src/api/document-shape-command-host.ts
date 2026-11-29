import type { DocumentModel } from '../domain/model.ts'
import type { DocumentCommand } from '../features/document/commands/document-commands.ts'
import type { DocumentEditorCommandRequest } from './document-editor-commands.ts'
import { DOCUMENT_SHAPE_COMMAND_IDS } from '../features/document/commands/document-shape-commands.ts'
import { DOCUMENT_CHART_COMMAND_IDS } from '../features/document/commands/document-chart-commands.ts'
import { DOCUMENT_DRAWING_COMMAND_IDS } from '../features/document/commands/document-drawing-commands.ts'
import { resolveDocumentSegmentHost } from './document-segments.ts'
import { documentBlockHostId } from '../features/document/model/document-block-host.ts'
import { resolveDocumentBlockHost } from '../features/document/services/document-block-host.ts'
import { assertDocumentWatermarkJson } from '../features/document/watermark/document-watermark-model.ts'

export function isDocumentShapeCommandId(id: string): boolean { return [...DOCUMENT_SHAPE_COMMAND_IDS, ...DOCUMENT_CHART_COMMAND_IDS, ...DOCUMENT_DRAWING_COMMAND_IDS].some(value => value === id) }
export function assertDocumentShapeRequestData(value: unknown): void {
  try { assertDocumentWatermarkJson(value, true, 32 * 1024 * 1024) }
  catch (cause) { throw new TypeError('文档形状命令必须是有限、无环的普通数据，不能包含访问器、隐藏字段或数组空洞。', { cause }) }
}
export function resolveDocumentShapeEditorRequest(model: DocumentModel, request: DocumentEditorCommandRequest): DocumentEditorCommandRequest {
  if (!isDocumentShapeCommandId(request.command.id)) return request
  assertDocumentShapeRequestData(request)
  const command = request.command
  if (command.id !== 'doc.command.insert-shape' && command.id !== 'doc.command.insert-chart') return request
  const segmentId = (command.id === 'doc.command.insert-shape' ? command.placement : command.chart.placement).anchor.segmentId
  if (segmentId === undefined) return request
  if (typeof segmentId !== 'string') throw new TypeError('文档形状内容区标识无效。')
  const host = resolveDocumentSegmentHost(model, segmentId)
  const identity = (value: DocumentCommand['host'] | null | undefined) => value ? documentBlockHostId(resolveDocumentBlockHost(model, value).sourceHost) : ''
  if (command.host && identity(command.host) !== identity(host)
    || request.selectionHost !== undefined && identity(request.selectionHost) !== identity(host)) throw new RangeError('文档形状的公开内容区、命令宿主与选区宿主不一致。')
  return { ...request, command: { ...command, ...(host ? { host } : {}) }, selectionHost: host ?? null }
}
