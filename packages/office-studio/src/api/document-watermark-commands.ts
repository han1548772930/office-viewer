import { DocInputKind } from '../domain/document-kinds'
import type { OfficeStudio } from './office-studio'
import { assertDocumentEditorCommandRequest, type DocumentEditorCommandRequest, type DocumentEditorCommandResult } from './document-editor-commands'
import { collapsedSelection, textTargets } from '../features/document/model/document-model'
import { cloneDocumentSelection } from '../features/document/model/document-table-selection'
import { documentModelForBlockHost, validateDocumentBlockHost } from '../features/document/services/document-block-host'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../features/document/model/document-block-host'
import type { DocumentWatermarkModel } from '../domain/document-watermark'
import { DOCUMENT_WATERMARK_COMMAND, DOCUMENT_WATERMARK_EDITOR_OPERATION } from '../features/document/watermark/document-watermark'
import { assertDocumentWatermarkJson, normalizeDocumentWatermark } from '../features/document/watermark/document-watermark-model'
import { requestDocumentWatermarkEditor } from './document-watermark-editors'

export interface DocumentWatermarkCommandParams extends Pick<Partial<DocumentEditorCommandRequest>,
  'unitId' | 'selection' | 'expectedRevision' | 'expectedHistoryGeneration' | 'inputGeneration'> {
  watermark: DocumentWatermarkModel | null
  host?: DocumentAuxiliaryBlockHost
}

export function assertDocumentWatermarkCommandParams(raw: unknown): void {
  assertDocumentWatermarkJson(raw, true)
  if (!raw || typeof raw !== 'object' || Array.isArray(raw)) throw new TypeError('作者水印命令需要普通参数对象。')
  const params = raw as Record<string, unknown>, wrapped = Object.hasOwn(params, 'command')
  const keys = wrapped ? ['unitId', 'command', 'selection', 'selectionHost', 'expectedRevision', 'expectedHistoryGeneration', 'inputGeneration']
    : ['unitId', 'watermark', 'selection', 'host', 'expectedRevision', 'expectedHistoryGeneration', 'inputGeneration']
  if (Object.keys(params).some(key => !keys.includes(key))) throw new TypeError('作者水印命令包含未知参数。')
  if (wrapped) {
    const request = raw as DocumentEditorCommandRequest
    assertDocumentEditorCommandRequest(request, DOCUMENT_WATERMARK_COMMAND)
    if (request.command.id !== DOCUMENT_WATERMARK_COMMAND || request.command.host) throw new TypeError('作者水印命令作用于完整文档。')
    if (request.command.watermark !== null) normalizeDocumentWatermark(request.command.watermark)
  } else {
    const input = raw as DocumentWatermarkCommandParams
    if (input.unitId !== undefined && (typeof input.unitId !== 'string' || !input.unitId.trim())
      || [input.expectedRevision, input.expectedHistoryGeneration, input.inputGeneration].some(value => value !== undefined && (!Number.isSafeInteger(value) || value < 0))) throw new TypeError('作者水印文档或版本参数无效。')
    if (input.host !== undefined) validateDocumentBlockHost(input.host)
    if (input.watermark !== null) normalizeDocumentWatermark(input.watermark)
  }
}

/** Flat Facade, toolbar and wrapped editor requests share the same transaction. */
export function registerDocumentWatermarkCommand(api: OfficeStudio, commit: (request: DocumentEditorCommandRequest) => DocumentEditorCommandResult): void {
  api.registerCommand<{ unitId?: string } | undefined, boolean>(DOCUMENT_WATERMARK_EDITOR_OPERATION, raw => {
    assertDocumentWatermarkJson(raw, true)
    if (raw !== undefined && (!raw || typeof raw !== 'object' || Array.isArray(raw) || Object.keys(raw).some(key => key !== 'unitId')
      || raw.unitId !== undefined && (typeof raw.unitId !== 'string' || !raw.unitId.trim()))) throw new TypeError('文档水印编辑请求无效。')
    return requestDocumentWatermarkEditor(api, raw?.unitId ?? api.activeDocumentId)
  })
  api.registerCommand<unknown, DocumentEditorCommandResult | boolean>(DOCUMENT_WATERMARK_COMMAND, raw => {
    assertDocumentWatermarkCommandParams(raw)
    if (raw && typeof raw === 'object' && Object.hasOwn(raw, 'command')) return commit(raw as DocumentEditorCommandRequest)
    const params = raw as DocumentWatermarkCommandParams, unitId = params.unitId ?? api.activeDocumentId, model = api.getDocumentModel(unitId)
    if (!model) return false
    const revision = api.getDocumentRevision(unitId), state = api.getDocumentInputState(unitId)
    const current = state?.valid && state.modelRevision === revision && state.location.kind === DocInputKind.Body ? state.location : undefined
    const host = params.host ?? (!params.selection ? current?.host : undefined), scoped = host ? documentModelForBlockHost(model, host) : model
    const first = textTargets(scoped)[0] ?? { blockId: scoped.blocks[0]?.id ?? unitId }
    const caret = current && sameDocumentBlockHost(current.host, host) ? current.selection : undefined
    const selection = params.selection ?? caret ?? collapsedSelection({ ...first, offset: 0 })
    const retainStory = !params.selection && params.host === undefined && state?.valid && state.modelRevision === revision && state.location.kind === DocInputKind.Story
    const request: DocumentEditorCommandRequest = { unitId, selection: cloneDocumentSelection(selection),
      ...(retainStory ? {} : { selectionHost: host ? { ...host } : null }),
      command: { id: DOCUMENT_WATERMARK_COMMAND, watermark: params.watermark === null ? null : normalizeDocumentWatermark(params.watermark) },
      expectedRevision: params.expectedRevision ?? revision,
      expectedHistoryGeneration: params.expectedHistoryGeneration ?? api.editor.history.captureSavepoint(unitId).generation,
      inputGeneration: params.inputGeneration ?? state?.generation }
    assertDocumentEditorCommandRequest(request, DOCUMENT_WATERMARK_COMMAND)
    return commit(request).changed
  })
}
