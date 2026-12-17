import { DocDrawingKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import type { DocumentDrawingRef } from '../../../domain/document-shapes'
import { cloneModel } from '../../../domain/serialization'
import { drawingRefKey } from '../../drawing-groups/drawing-group-model'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { sameDocumentNoteObjectFocus, sameDocumentInputLocation, type DocumentInputSession } from '../model/document-input-session'
import type { DocumentSelection } from '../model/document-model'

/** A toolbar/menu belongs to one rendered object selection, including its user. */
export interface DocumentDrawingUiTarget {
  owner: object
  source: DocumentModel
  refs: DocumentDrawingRef[]
  selection: DocumentSelection
  userId: string
  host?: DocumentAuxiliaryBlockHost
  session?: DocumentInputSession
}
export function captureDocumentDrawingUiTarget(owner: object, source: DocumentModel, refs: readonly DocumentDrawingRef[],
  selection: DocumentSelection, userId: string, host?: DocumentAuxiliaryBlockHost, session?: DocumentInputSession): DocumentDrawingUiTarget {
  return { owner, source, refs: cloneModel([...refs]), selection: cloneModel(selection), userId,
    ...(host ? { host: cloneModel(host) } : {}), ...(session ? { session: cloneModel(session) } : {}) }
}
export function documentDrawingUiTargetCurrent(target: DocumentDrawingUiTarget | undefined, current: {
  owner: object; source: DocumentModel; refs: readonly DocumentDrawingRef[]; selection: DocumentSelection; userId: string
  host?: DocumentAuxiliaryBlockHost; session?: DocumentInputSession; requireSession?: boolean; disabled?: boolean
}): target is DocumentDrawingUiTarget {
  if (!target || current.disabled || target.owner !== current.owner || target.source !== current.source || target.userId !== current.userId
    || !target.refs.length || target.refs.length > 1000 || new Set(target.refs.map(drawingRefKey)).size !== target.refs.length
    || JSON.stringify(target.refs) !== JSON.stringify(current.refs) || !sameDocumentBlockHost(target.host, current.host)
    || JSON.stringify(target.selection) !== JSON.stringify(current.selection)) return false
  const before = target.session, latest = current.session
  if (before?.noteObject || latest?.noteObject) {
    const ref = target.refs[0]
    return !!before && !!latest && !before.valid && !latest.valid && target.refs.length === 1 && ref?.kind === DocDrawingKind.Image
      && latest.noteObject?.imageId === ref.id && sameDocumentBlockHost(latest.noteObject.host, current.host)
      && sameDocumentNoteObjectFocus(before.noteObject, latest.noteObject)
      && before.generation === latest.generation && before.modelRevision === latest.modelRevision
  }
  return !current.requireSession && !before || !!before?.valid && !!latest?.valid && before.generation === latest.generation
    && before.modelRevision === latest.modelRevision && sameDocumentInputLocation(before.location, latest.location)
}
