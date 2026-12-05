import type { DocumentContentControl, DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { effectiveNativeDocumentProtectionMode } from '../model/document-review-protection'
import { collapsedSelection, runText, sameTarget, textTargets, runsForTarget, type DocumentSelection } from '../model/document-model'
import { assertDocumentPermission, permissionTargetsForChangedBlocks, type DocumentPermissionContext } from '../permissions/document-permissions'
import { prepareDocumentContentControlTextInputSelection, resolveDocumentContentControlTextInputId,
  synchronizeDocumentContentControlsAfterEdit } from './content-control-editing'
import { assertDocumentProtectedFormControl, finishDocumentProtectedFormEdit } from './document-protected-form'
import { replaceSelectionText } from './document-text-replacement'

export type DocumentProtectedFormTextCommand = { id: 'doc.command.insert-text'; text: string; activeContentControlId?: string }
  | { id: 'doc.command.delete'; direction: -1 | 1; activeContentControlId?: string }

function inlineTextField(model: DocumentModel, selection: DocumentSelection, actor: DocumentPermissionContext,
  explicitId?: string): DocumentContentControl {
  if (actor.readOnly || effectiveNativeDocumentProtectionMode(model) !== 'forms' || selection.tableSelection
    || selection.focus.row !== undefined || !sameTarget(selection.anchor, selection.focus)) throw new Error('OFORM text input must stay inside one inline text field.')
  const id = resolveDocumentContentControlTextInputId(model, selection, explicitId)
  const control = model.contentControls?.find(item => item.id === id)
  if (!control || control.type !== 'text' || control.blockId !== selection.focus.blockId || control.blockRange
    || control.tableRowRange || control.dataBinding || !control.metadata?.nativeOformRole) throw new Error('OFORM protected input requires an eligible inline text field.')
  assertDocumentProtectedFormControl(model, control.id, actor)
  return control
}

/** The input bridge uses the very same capability check as the write transaction. */
export function canInputDocumentProtectedFormText(model: DocumentModel, selection: DocumentSelection,
  actor: DocumentPermissionContext, activeControlId?: string): boolean {
  try { inlineTextField(model, selection, actor, activeControlId); return true } catch { return false }
}

export function applyDocumentProtectedFormTextInput(model: DocumentModel, selection: DocumentSelection,
  command: DocumentProtectedFormTextCommand, actor: DocumentPermissionContext): DocumentSelection {
  const control = inlineTextField(model, selection, actor, command.activeContentControlId)
  const text = command.id === 'doc.command.insert-text' ? command.text : ''
  if (typeof text !== 'string' || /[\r\n\u2028\u2029\uFFFC]/u.test(text)) throw new RangeError('OFORM input must be text without line breaks or embedded objects.')
  if (command.id === 'doc.command.delete' && command.direction !== -1 && command.direction !== 1) throw new RangeError('OFORM delete requires a backward or forward direction.')
  const collapsed = selection.anchor.offset === selection.focus.offset
  if (command.id === 'doc.command.insert-text' && !text && collapsed) return selection
  let splice = prepareDocumentContentControlTextInputSelection(model, selection, { controlId: control.id })
  if (command.id === 'doc.command.delete' && splice.anchor.offset === splice.focus.offset) {
    const caret = splice.focus.offset
    if (command.direction === -1 && caret === control.startOffset || command.direction === 1 && caret === control.endOffset) return selection
    const paragraph = runText(runsForTarget(model, splice.focus))
    const unit = new Intl.Segmenter(undefined, { granularity: 'grapheme' }).segment(paragraph)
      .containing(command.direction === -1 ? caret - 1 : caret)
    if (!unit || unit.index < control.startOffset || unit.index + unit.segment.length > control.endOffset
      || (command.direction === -1 ? unit.index + unit.segment.length !== caret : unit.index !== caret)) return selection
    splice = { anchor: { ...splice.anchor, offset: unit.index }, focus: { ...splice.focus, offset: unit.index + unit.segment.length } }
  }
  const candidate = cloneModel(model)
  const next = replaceSelectionText(candidate, splice, text, undefined, { activeControlId: control.id })
  synchronizeDocumentContentControlsAfterEdit(model, candidate, { origin: 'text-input', selection: splice, activeControlId: control.id })
  assertDocumentPermission(model.permissionRules ?? [], actor, 'edit', permissionTargetsForChangedBlocks(model, candidate))
  candidate.wordCount = textTargets(candidate).reduce((count, target) => count + runText(runsForTarget(candidate, target)).replace(/\s/g, '').length, 0)
  // A protected command publishes only after checking this detached candidate. Register
  // the receipt on the actual transaction draft so undo/redo cannot bypass the role.
  finishDocumentProtectedFormEdit(model, candidate, new Set([control.id]), actor, model)
  return collapsedSelection(next.focus)
}
