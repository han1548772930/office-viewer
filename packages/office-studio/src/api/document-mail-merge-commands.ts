import type { OfficeStudio } from './office-studio'
import type { OfficeComputeClient } from '../compute/client'
import type { DocumentSelection } from '../features/document/model/document-model'
import type { DocumentAuxiliaryBlockHost } from '../features/document/model/document-block-host'
import { getDocumentMailMergeData, setDocumentMailMergeData, type DocumentMailMergeData } from '../features/document/services/document-mail-merge-data'
import { assertDocumentMailMergeReadable, generateDocumentMailMerge, insertDocumentMailMergeField, prepareDocumentMailMergeRecord,
  type DocumentMailMergeGenerateOptions, type DocumentMailMergeOutput, type DocumentMailMergeRecordOptions } from '../features/document/services/document-mail-merge'
import { importDocumentMailMergeData, type DocumentMailMergeImportOptions } from '../features/document/services/document-mail-merge-import'
import { assertDocumentPermission } from '../features/document/permissions/document-permissions'
import { documentMailMergeConnection, documentMailMergeConnectionInput, readDocumentMailMergeConnectionData } from '../features/document/services/document-mail-merge-connection'
import type { DocumentMailMergeConnection } from '../features/document/model/document-mail-merge-connection'
import { queryDocumentMailMergeDataInWorker } from '../features/document/services/document-mail-merge-query-worker'

export interface DocumentMailMergeExecutionContext { unitId: string; expectedRevision?: number; expectedHistoryGeneration?: number }
export function registerDocumentMailMergeCommands(api: OfficeStudio, client: OfficeComputeClient): void {
  const historyGeneration = (unitId: string) => api.editor.history.captureSavepoint(unitId).generation
  const current = (input: DocumentMailMergeExecutionContext) => {
    if (api.isDisposed) throw new Error('OfficeStudio has been disposed')
    const model = api.getDocumentModel(input.unitId)
    if (!model || input.expectedRevision !== undefined && input.expectedRevision !== api.getDocumentRevision(input.unitId)
      || input.expectedHistoryGeneration !== undefined && input.expectedHistoryGeneration !== historyGeneration(input.unitId)) throw new Error('邮件合并模板已更改，请重新打开面板。')
    api.assertContentReadAllowed(input.unitId)
    return model
  }
  const permission = (unitId: string) => ({ documentId: unitId, userId: api.currentUserId })
  const data = (input: DocumentMailMergeExecutionContext) => {
    const model = current(input); assertDocumentMailMergeReadable(model, permission(input.unitId))
    return getDocumentMailMergeData(model)
  }
  const requiredData = (input: DocumentMailMergeExecutionContext) => {
    const value = data(input)
    if (!value) throw new RangeError('请先添加邮件合并数据源。')
    return value
  }
  api.registerCommand<DocumentMailMergeExecutionContext, DocumentMailMergeData | undefined>('doc.operation.get-mail-merge-data', data)
  api.registerCommand<DocumentMailMergeExecutionContext, DocumentMailMergeConnection | undefined>('doc.operation.get-mail-merge-connection', input => {
    const model = current(input); assertDocumentMailMergeReadable(model, permission(input.unitId))
    return documentMailMergeConnection(model)
  })
  api.registerCommand<DocumentMailMergeExecutionContext & { data?: DocumentMailMergeData }, boolean>('doc.command.set-mail-merge-data', input => {
    const model = current(input); assertDocumentMailMergeReadable(model, permission(input.unitId))
    assertDocumentPermission(model.permissionRules ?? [], permission(input.unitId), 'edit')
    return api.commitDocument(input.unitId, 'Set mail merge recipients', model => { setDocumentMailMergeData(model, input.data) })
  })
  api.registerCommand<DocumentMailMergeExecutionContext & { name: string; selection: DocumentSelection; host?: DocumentAuxiliaryBlockHost }, { id: string; selection: DocumentSelection }>('doc.command.insert-mail-merge-field', input => {
    const recipients = requiredData(input)
    if (!recipients.fields.includes(input.name)) throw new RangeError('数据源中不存在所选合并字段。')
    let result!: { id: string; selection: DocumentSelection }
    api.commitDocument(input.unitId, 'Insert mail merge field', model => { result = insertDocumentMailMergeField(model, input.selection, input.name, permission(input.unitId), input.host) })
    return result
  })
  api.registerCommand<DocumentMailMergeExecutionContext & DocumentMailMergeRecordOptions, DocumentMailMergeOutput>('doc.operation.preview-mail-merge', input => {
    return prepareDocumentMailMergeRecord(current(input), requiredData(input), { ...input, keepFields: true }, permission(input.unitId))
  })
  api.registerCommand<DocumentMailMergeExecutionContext & DocumentMailMergeRecordOptions, string>('doc.command.create-mail-merge-document', input => {
    const source = current(input), recipients = requiredData(input), context = permission(input.unitId)
    api.assertCanExportDocument(input.unitId)
    assertDocumentMailMergeReadable(source, context, true)
    const result = prepareDocumentMailMergeRecord(source, recipients, { ...input, keepFields: false }, context)
    current(input); api.assertCanExportDocument(input.unitId); assertDocumentMailMergeReadable(source, context, true)
    return api.createDocument(result.model, true).id!
  })
  const capture = (input: DocumentMailMergeExecutionContext, output = true) => {
    const source = current(input), userId = api.currentUserId, revision = api.getDocumentRevision(input.unitId), generation = historyGeneration(input.unitId)
    return () => {
      current({ unitId: input.unitId, expectedRevision: revision, expectedHistoryGeneration: generation })
      if (api.currentUserId !== userId) throw new Error('邮件合并期间用户身份已改变。')
      assertDocumentMailMergeReadable(source, permission(input.unitId), output)
      if (output) api.assertCanExportDocument(input.unitId)
    }
  }
  api.registerCommand<DocumentMailMergeExecutionContext & DocumentMailMergeGenerateOptions, Promise<DocumentMailMergeOutput[]>>('doc.operation.generate-mail-merge', input => {
    const check = capture(input), source = current(input), recipients = requiredData(input)
    return generateDocumentMailMerge(source, recipients, { ...input, assertCurrent: () => { check(); input.assertCurrent?.(); check() } }, permission(input.unitId))
  }, { asynchronous: true })
  api.registerCommand<DocumentMailMergeExecutionContext & DocumentMailMergeImportOptions & { source: Blob | string }, Promise<DocumentMailMergeData>>('doc.operation.import-mail-merge-data', input => {
    return importDocumentMailMergeData(input.source, client, input.unitId, api.getDocumentRevision(input.unitId), input, capture(input, false), api.currentUserId,
      () => api.createParserClient())
  }, { asynchronous: true })
  api.registerCommand<DocumentMailMergeExecutionContext & DocumentMailMergeImportOptions, Promise<DocumentMailMergeData>>('doc.operation.import-mail-merge-connection', async input => {
    const check = capture(input, false); input.signal?.throwIfAborted(); check()
    const connection = documentMailMergeConnection(current(input))
    if (!connection) throw new Error('当前文档没有原生邮件合并连接。')
    const revision = api.getDocumentRevision(input.unitId), userId = api.currentUserId
    return readDocumentMailMergeConnectionData(documentMailMergeConnectionInput(connection), input, check,
      (source, options) => importDocumentMailMergeData(source, client, input.unitId, revision, options, check, userId, () => api.createParserClient()),
      (data, query, assertCurrent) => queryDocumentMailMergeDataInWorker(data, query, { unitId: input.unitId, baseRevision: revision,
        workerFactory: () => api.createAuxiliaryWorker('documentMailMergeQuery', input.unitId), signal: input.signal, memoryBudgetBytes: Math.min(client.memoryBudgetBytes, 64 * 1024 * 1024), assertCurrent }))
  }, { asynchronous: true })
}
