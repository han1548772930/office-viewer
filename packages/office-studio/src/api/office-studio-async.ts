import { OfficeStudio, type OfficeStudioOptions } from './office-studio'
import { prepareDocumentSnapshotInput, type DocumentSnapshotPreparationOptions } from '../features/document/services/document-snapshot-preparation'

/** Prepare the legacy snapshot before any editor/store/history is published. */
export async function createOfficeStudioAsync(options: OfficeStudioOptions = {}, preparation: DocumentSnapshotPreparationOptions = {}): Promise<OfficeStudio> {
  const document = options.document ? await prepareDocumentSnapshotInput(options.document, preparation) : options.document
  if (preparation.signal?.aborted) throw new DOMException('文档快照打开已取消。', 'AbortError')
  if (preparation.current && !preparation.current()) throw new Error('文档快照打开上下文已失效。')
  return new OfficeStudio({ ...options, document })
}
