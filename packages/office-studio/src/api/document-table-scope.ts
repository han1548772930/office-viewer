import { DocInputKind } from '../domain/document-kinds'
import type { FDocument } from './facade'
import type { DocumentModel } from '../domain/model'
import { cloneModel } from '../domain/serialization'
import { clampPoint, collapsedSelection, textTargets, type DocumentSelection } from '../features/document/model/document-model'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../features/document/model/document-block-host'

export interface DocumentTableApiScope { model: DocumentModel; host?: DocumentAuxiliaryBlockHost; segmentId: string }
export function documentTableApiScope(document: FDocument, segmentId = ''): DocumentTableApiScope {
  // Resolve and validate public IDs at the API boundary. The domain/table
  // engine receives a typed host and never interprets public segment strings.
  const host = document.getSegmentHost(segmentId), model = document.getSegmentModel(segmentId)
  return { model, host: host && { ...host }, segmentId }
}
/** An unrelated body/story caret never supplies coordinates to another host.
 * Headless commands use an existing text target without manufacturing content. */
export function documentTableApiSelection(document: FDocument, scope: DocumentTableApiScope): DocumentSelection {
  const session = document.getInputState()
  if (session?.valid && session.modelRevision === document.getModelRevision() && session.location.kind === DocInputKind.Body
    && sameDocumentBlockHost(session.location.host, scope.host)) {
    const selection = session.location.selection
    return { ...cloneModel(selection), anchor: clampPoint(scope.model, selection.anchor), focus: clampPoint(scope.model, selection.focus) }
  }
  const target = textTargets(scope.model)[0]
  if (!target) throw new RangeError('表格操作的内容区没有真实输入定位点。')
  return collapsedSelection({ ...target, offset: 0 })
}
