import { OfficeStudio, type OfficeStudioOptions } from './office-studio'
import { prepareDocumentSnapshotInput, releaseDocumentSnapshotPreparationOwner, type DocumentSnapshotPreparationOptions } from '../features/document/services/document-snapshot-preparation'
import { createBootstrapAuxiliaryWorker, defaultAuxiliaryWorkerRequest } from './office-auxiliary-worker-service.ts'

/** Prepare the legacy snapshot before any editor/store/history is published. */
export async function createOfficeStudioAsync(options: OfficeStudioOptions = {}, preparation: DocumentSnapshotPreparationOptions = {}): Promise<OfficeStudio> {
  const owner = preparation.owner ?? {}, factory = options.auxiliaryWorkerFactory
  if (factory !== undefined && typeof factory !== 'function') throw new TypeError('办公功能 Worker 服务必须提供独立 Worker 工厂。')
  try {
    const document = options.document ? await prepareDocumentSnapshotInput(options.document, { ...preparation, owner,
      workerFactory: preparation.workerFactory ?? (factory ? () => createBootstrapAuxiliaryWorker(factory,
        defaultAuxiliaryWorkerRequest('documentSnapshot', typeof options.document?.id === 'string' ? options.document.id : undefined)) : undefined) }) : options.document
    if (preparation.signal?.aborted) throw new DOMException('文档快照打开已取消。', 'AbortError')
    if (preparation.current && !preparation.current()) throw new Error('文档快照打开上下文已失效。')
    return new OfficeStudio({ ...options, document })
  } finally { if (!preparation.owner) releaseDocumentSnapshotPreparationOwner(owner) }
}
