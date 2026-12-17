import { DocControlType, DocHostKind } from '../../../domain/document-kinds'
import type { DocumentContentControl, DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { documentBlockHostForId, sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { effectiveNativeDocumentProtectionMode } from '../model/document-review-protection'
import { collapsedSelection, runText, sameTarget, textTargets, runsForTarget, type DocumentSelection } from '../model/document-model'
import { assertDocumentPermission, permissionTargetsForChangedBlocks, type DocumentPermissionContext } from '../permissions/document-permissions'
import { prepareDocumentContentControlTextInputSelection, resolveDocumentContentControlTextInputId,
  synchronizeDocumentContentControlsAfterEdit } from './content-control-editing'
import { synchronizeDocumentContentControlBindings } from './content-control-bindings'
import { assertDocumentProtectedFormControl, finishDocumentProtectedFormEdit } from './document-protected-form'
import { applyDocumentBlockHostModel, documentModelForBlockHost } from './document-block-host'
import { replaceSelectionText } from './document-text-replacement'

export type DocumentProtectedFormTextCommand = { id: 'doc.command.insert-text'; text: string; activeContentControlId?: string }
  | { id: 'doc.command.delete'; direction: -1 | 1; activeContentControlId?: string }

function inlineTextField(model: DocumentModel, selection: DocumentSelection, actor: DocumentPermissionContext,
  explicitId?: string, host?: DocumentAuxiliaryBlockHost): { control: DocumentContentControl; scoped: DocumentModel } {
  if (actor.readOnly || effectiveNativeDocumentProtectionMode(model) !== 'forms' || selection.tableSelection
    || selection.focus.row !== undefined || !sameTarget(selection.anchor, selection.focus)) throw new Error('Protected form input must stay inside one inline text field.')
  if (host?.kind === DocHostKind.NoteDecoration) throw new Error('Note separators cannot be filled as forms.')
  const scoped = host ? documentModelForBlockHost(model, host, true) : model
  const id = resolveDocumentContentControlTextInputId(scoped, selection, explicitId)
  const control = scoped.contentControls?.find(item => item.id === id)
  if (!control || control.type !== DocControlType.Text || control.blockId !== selection.focus.blockId || control.blockRange
    || control.tableRowRange || control.dataBinding || (host && control.placement !== 'inline')
    || !sameDocumentBlockHost(documentBlockHostForId(model, control.blockId), host)) {
    throw new Error('Protected form input requires an eligible inline text field in the addressed story.')
  }
  // Auxiliary native SDTs are writable. Their OPC parts do not yet support OFORM role ownership.
  if (host ? control.metadata?.nativeOformRole !== undefined : !control.metadata?.nativeOformRole) {
    throw new Error('This protected text field does not have eligible OFORM ownership.')
  }
  assertDocumentProtectedFormControl(model, control.id, actor)
  return { control, scoped }
}

/** The input bridge uses the very same capability check as the write transaction. */
export function canInputDocumentProtectedFormText(model: DocumentModel, selection: DocumentSelection,
  actor: DocumentPermissionContext, activeControlId?: string, host?: DocumentAuxiliaryBlockHost): boolean {
  try { inlineTextField(model, selection, actor, activeControlId, host); return true } catch { return false }
}

export function applyDocumentProtectedFormTextInput(model: DocumentModel, selection: DocumentSelection,
  command: DocumentProtectedFormTextCommand, actor: DocumentPermissionContext, host?: DocumentAuxiliaryBlockHost): DocumentSelection {
  const { control, scoped } = inlineTextField(model, selection, actor, command.activeContentControlId, host)
  const text = command.id === 'doc.command.insert-text' ? command.text : ''
  if (typeof text !== 'string' || /[\r\n\u2028\u2029\uFFFC]/u.test(text)) throw new RangeError('OFORM input must be text without line breaks or embedded objects.')
  if (command.id === 'doc.command.delete' && command.direction !== -1 && command.direction !== 1) throw new RangeError('OFORM delete requires a backward or forward direction.')
  const collapsed = selection.anchor.offset === selection.focus.offset
  if (command.id === 'doc.command.insert-text' && !text && collapsed) return selection
  let splice = prepareDocumentContentControlTextInputSelection(scoped, selection, { controlId: control.id })
  if (command.id === 'doc.command.delete' && splice.anchor.offset === splice.focus.offset) {
    const caret = splice.focus.offset
    if (command.direction === -1 && caret === control.startOffset || command.direction === 1 && caret === control.endOffset) return selection
    const paragraph = runText(runsForTarget(scoped, splice.focus))
    const unit = new Intl.Segmenter(undefined, { granularity: 'grapheme' }).segment(paragraph)
      .containing(command.direction === -1 ? caret - 1 : caret)
    if (!unit || unit.index < control.startOffset || unit.index + unit.segment.length > control.endOffset
      || (command.direction === -1 ? unit.index + unit.segment.length !== caret : unit.index !== caret)) return selection
    splice = { anchor: { ...splice.anchor, offset: unit.index }, focus: { ...splice.focus, offset: unit.index + unit.segment.length } }
  }
  const candidate = cloneModel(model)
  const target = host ? documentModelForBlockHost(candidate, host, true) : candidate
  let next = replaceSelectionText(target, splice, text, undefined, { activeControlId: control.id })
  if (host) applyDocumentBlockHostModel(candidate, host, target)
  const editResult = synchronizeDocumentContentControlsAfterEdit(model, candidate, { origin: 'text-input', selection: splice, activeControlId: control.id })
  const filled = new Set([control.id])
  if (host && control.form?.key) {
    const edits = synchronizeDocumentContentControlBindings(model, candidate, {
      host, selection: next, sourceSelection: splice, activeControlId: control.id, editResult, permissionContext: actor,
      assertValueWrite: (draft, id) => {
        if (filled.has(id)) return
        const peer = draft.contentControls?.find(item => item.id === id)
        const peerHost = peer && documentBlockHostForId(draft, peer.blockId)
        if (peerHost?.kind === DocHostKind.NoteDecoration) throw new Error('Note separators cannot be filled as forms.')
        if (peerHost && peer?.metadata?.nativeOformRole !== undefined) throw new Error('Auxiliary stories do not support OFORM role ownership.')
        assertDocumentProtectedFormControl(draft, id, actor)
        filled.add(id)
      },
    })
    next = edits.selection ?? next
    if (!edits.textEdits.some(edit => !edit.host)) candidate.wordCount = model.wordCount
  }
  assertDocumentPermission(model.permissionRules ?? [], actor, 'edit', permissionTargetsForChangedBlocks(model, candidate))
  if (!host) candidate.wordCount = textTargets(candidate).reduce((count, target) => count + runText(runsForTarget(candidate, target)).replace(/\s/g, '').length, 0)
  // A protected command publishes only after checking this detached candidate. Register
  // the receipt on the actual transaction draft so undo/redo cannot bypass the role.
  finishDocumentProtectedFormEdit(model, candidate, filled, actor, model)
  return collapsedSelection(next.focus)
}
