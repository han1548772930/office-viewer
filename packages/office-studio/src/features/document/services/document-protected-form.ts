import { DocControlType, DocHostKind } from '../../../domain/document-kinds'
import { documentControlBlockOwner } from '../model/content-control-owner'
import type { DocumentContentControl, DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'
import { documentContentControlOwnedBlockIds, resolveDocumentContentControlBlocks } from '../model/content-control-block-range'
import { partitionDocumentContentControlNoteRuns } from '../model/content-control-note-boundary'
import { documentBlockHostForId, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { findDocumentBlock, type DocumentImage } from '../model/document-model'
import { assertNativeDocumentProtectionAllows, noteRestrictedDocumentMutation } from '../model/document-review-protection'
import { canTrackDocumentInlineRuns, documentRevisionState } from '../model/document-revisions'
import { documentTextFieldParagraphs, documentTextFieldRanges } from '../model/document-text-fields'
import type { DocumentImageEntry } from '../images/document-image-model'
import { documentContentControlPicture } from './content-control-picture'
import { assertDocumentOformFieldRole } from '../permissions/document-oform-field-roles'
import { documentContentControlPermissionTargets } from '../permissions/content-control-permissions'
import { assertDocumentPermission, permissionTargetsForImage, type DocumentPermissionContext } from '../permissions/document-permissions'
import { assertDocumentContentControlValueEditable } from './content-controls'
import { documentModelForBlockHost } from './document-block-host'
import { assertDocumentCustomXmlBindings } from './document-custom-xml-validation'
import { isDocumentNativeSignatureField } from './document-native-signature-field'

const scalarTypes = new Set(['text', 'richText', 'date', 'dropDownList', 'comboBox', 'checkbox'])

function formControlError(id: string): Error { return new Error(`表单保护不允许修改此控件的内容范围：${id}`) }

/** An allowed input has a real scalar/asset range and must obey host view/edit
 * rules, its own lock, ancestor locks and any locked XML/radio destination. */
export function assertDocumentProtectedFormControl(model: DocumentModel, id: string, actor: DocumentPermissionContext,
  intent: 'value' | 'signature' = 'value'): DocumentImageEntry | undefined {
  assertNativeDocumentProtectionAllows(model, 'fillForm')
  if (actor.readOnly) throw new Error('当前工作台只读，不能填写表单。')
  const candidates = model.contentControls?.filter(item => item.id === id)
  const control = candidates?.length === 1 ? candidates[0] : undefined
  if (!control || control.temporary || control.tableRowRange || control.metadata?.officeStoryLockSource
    || !scalarTypes.has(control.type) && control.type !== DocControlType.Picture) throw formControlError(id)
  assertDocumentOformFieldRole(model, control, actor)
  const host = documentControlBlockOwner(model, control)
  const scoped = host ? documentModelForBlockHost(model, host, true) : model
  const block = findDocumentBlock(scoped, control.blockId)
  if (!block) throw formControlError(id)
  const range = control.blockRange && resolveDocumentContentControlBlocks(scoped, control.blockRange)
  const owned = range ? documentContentControlOwnedBlockIds(range) : new Set([block.id])
  const picture = control.type === DocControlType.Picture ? documentContentControlPicture(scoped, control) : undefined
  const targets = documentContentControlPermissionTargets(scoped, control, model)
  if (picture) targets.push(...permissionTargetsForImage(scoped, picture.imageId))
  assertDocumentPermission(model.permissionRules ?? [], actor, 'view', targets)
  assertDocumentPermission(model.permissionRules ?? [], actor, 'edit', targets)
  if (isDocumentNativeSignatureField(control) !== (intent === 'signature')) throw new Error('签名字段必须通过签名填写或清除命令修改。')
  assertDocumentContentControlValueEditable(scoped, id)
  // Current revisions stay intact while filling. An edit of a paragraph that
  // holds pending revision anchors needs a native range map before it is safe.
  if (model.metadata?.documentRevisions !== undefined) {
    const revisions = documentRevisionState(model)
    if (revisions.changes.some(change => owned.has(change.blockId))
      || revisions.unresolved.some(change => change.blockIds.some(blockId => owned.has(blockId)))) throw formControlError(id)
  }
  const paragraphs = documentTextFieldParagraphs(scoped), fields = documentTextFieldRanges(scoped)
  if (range) {
    const ownedText = paragraphs.filter(entry => owned.has(entry.block.id))
    if (!ownedText.length && !picture || range.blocks.some(item => !ownedText.some(entry => entry.block.id === item.id) && item.id !== picture?.block.id)
      || ownedText.some(entry => !canTrackDocumentInlineRuns(entry.block.runs, true))
      || fields.some(field => ownedText.some(entry => field.absoluteStart <= entry.absoluteEnd && field.absoluteEnd >= entry.absoluteStart))) {
      // Replacing an already owned inline picture does not need to replace any paragraph.
      if (!picture) throw formControlError(id)
    }
  } else if (!picture) {
    const line = paragraphs.find(entry => entry.block.id === block.id)
    if (!line || !canTrackDocumentInlineRuns(partitionDocumentContentControlNoteRuns(block.runs, control).selected, true)) throw formControlError(id)
    const start = line.absoluteStart + control.startOffset, end = line.absoluteStart + control.endOffset
    if (fields.some(field => field.absoluteStart < end && field.absoluteEnd > start)) throw formControlError(id)
  }
  return picture
}

/** Filling a picture changes the asset in the existing frame. Explicitly
 * select asset fields so command parameters cannot smuggle drawing settings. */
export function documentProtectedFormPicture(input: DocumentImage, current?: DocumentImage): DocumentImage {
  if (typeof input?.src !== 'string' || !input.src || typeof input.alt !== 'string'
    || ![input.width, input.height].every(value => typeof value === 'number' && Number.isFinite(value) && value > 0)) throw new TypeError('表单图片无效。')
  const original: DocumentImage = current ?? { src: '', alt: '', width: input.width, height: input.height }
  const { src: _src, alt: _alt, resourceId: _resourceId, mimeType: _mimeType, byteLength: _byteLength, intrinsicWidth: _intrinsicWidth,
    intrinsicHeight: _intrinsicHeight, originalSource: _originalSource, ...frame } = original
  const asset = { src: input.src, alt: input.alt }
  // A caller cannot reuse the resource identity of an unrelated drawing.
  for (const key of ['mimeType', 'originalSource'] as const) {
    if (input[key] !== undefined && typeof input[key] !== 'string') throw new TypeError('表单图片资源无效。')
    if (input[key] !== undefined) Object.assign(asset, { [key]: input[key] })
  }
  for (const key of ['byteLength', 'intrinsicWidth', 'intrinsicHeight'] as const) {
    if (input[key] !== undefined && (!Number.isFinite(input[key]) || input[key]! <= 0)) throw new TypeError('表单图片尺寸无效。')
    if (input[key] !== undefined) Object.assign(asset, { [key]: input[key] })
  }
  return { ...frame, ...asset }
}

function comparableControl(control: DocumentContentControl, filled: boolean): object {
  const { blockId: _block, blockRange: _blockRange, startOffset: _start, endOffset: _end,
    startNoteReferenceCount: _startNotes, endNoteReferenceCount: _endNotes, ...definition } = control
  if (!filled) return definition
  const { value: _value, checked: _checked, dateValue: _date, showingPlaceholder: _placeholder, checkbox, dataBinding, metadata, ...props } = definition
  const { checked: _checkedState, ...checkboxDefinition } = checkbox ?? {}
  const { cachedResult: _cache, dirty: _dirty, ...binding } = dataBinding ?? {}
  const { pictureBlockId: _picture, pictureAnchorBlockId: _anchor, pictureTailBlockId: _tail, pictureImage: _image, ...otherMetadata } = metadata ?? {}
  if (control.type === DocControlType.Picture) return { ...props, metadata: otherMetadata, checkbox: checkboxDefinition, dataBinding: binding }
  return { ...props, metadata, checkbox: checkboxDefinition, dataBinding: binding }
}

function unchangedOtherHosts(before: DocumentModel, after: DocumentModel, hosts: readonly DocumentAuxiliaryBlockHost[]): boolean {
  for (const key of ['footnotes', 'endnotes'] as const) {
    const kind = key === 'footnotes' ? 'footnote' : 'endnote'
    const original = before[key] ?? {}, next = after[key] ?? {}
    if (Object.keys(original).length !== Object.keys(next).length || Object.entries(original).some(([id, note]) =>
      !equivalentModelData(note, next[id], hosts.some(host => host.kind === DocHostKind.Note && host.noteKind === kind && host.noteId === id) ? ['text', 'content'] : []))) return false
  }
  const stories = (model: DocumentModel) => Object.fromEntries(Object.entries(model.sectionHeaderFooters ?? {}).map(([id, value]) => {
    const edited = hosts.filter((host): host is Extract<DocumentAuxiliaryBlockHost, { kind: 'story' }> => host.kind === DocHostKind.Story && host.sectionId === id)
    if (!edited.length) return [id, value]
    const section = { ...value, storyContent: { ...value.storyContent }, pageFields: value.pageFields?.filter(field => !edited.some(host => host.story === field.story)) }
    for (const { story } of edited) { section[story] = ''; delete section.storyContent[story] }
    if (!section.pageFields?.length) delete section.pageFields
    return [id, section]
  }))
  return equivalentModelData(stories(before), stories(after))
}

/** Finalize a result built exclusively by existing value setters and their
 * scalar binding planner. No raw candidate XML or content-editor operation is
 * accepted here. Retain the exact verified pair for guarded history replay. */
export function finishDocumentProtectedFormEdit(before: DocumentModel, after: DocumentModel, filled: ReadonlySet<string>,
  actor: DocumentPermissionContext, install?: DocumentModel): void {
  const original = before.contentControls ?? [], next = after.contentControls ?? []
  const nextById = new Map(next.map(control => [control.id, control]))
  if (original.length !== next.length || nextById.size !== next.length || original.some(control => {
    const candidate = nextById.get(control.id), filling = filled.has(control.id)
    return !candidate || !equivalentModelData(comparableControl(control, filling), comparableControl(candidate, filling))
  })) throw new Error('表单保护不允许修改控件定义或增删控件。')
  const hosts = original.filter(control => filled.has(control.id)).flatMap(control => {
    const host = documentBlockHostForId(before, control.blockRange?.blockIds[0] ?? control.blockId)
    return host ? [host] : []
  })
  const threads = (model: DocumentModel) => Object.fromEntries(Object.entries(model.comments ?? {}).map(([id,
    { anchor: _anchor, referenceText: _reference, updatedAt: _updated, ...thread }]) => [id, thread]))
  // Scalar replacement can move reference anchors; it cannot edit threads,
  // remove authors' notes, change settings, or replace unrelated object data.
  if (!equivalentModelData(threads(before), threads(after)) || !equivalentModelData(before, after,
    ['blocks', 'sectionHeaderFooters', 'footnotes', 'endnotes', 'comments', 'contentControls', 'customXmlParts', 'metadata', 'wordCount', 'modified'])
    || !unchangedOtherHosts(before, after, hosts)
    || !equivalentModelData(before.metadata ?? {}, after.metadata ?? {}, ['officeBookmarks'])) {
    throw new Error('表单保护不允许修改文档设置、评论或其他内容。')
  }
  for (const [id, thread] of Object.entries(after.comments ?? {})) thread.updatedAt = before.comments![id]!.updatedAt
  const stores = new Set(original.filter(control => filled.has(control.id)).flatMap(control =>
    control.dataBinding?.storeItemID ? [control.dataBinding.storeItemID.toLowerCase()] : []))
  const parts = before.customXmlParts ?? [], newParts = after.customXmlParts ?? []
  if (parts.length !== newParts.length || parts.some((part, index) => {
    const next = newParts[index]
    return !equivalentModelData(part, next, ['xml']) || part.xml !== next?.xml && (!part.storeItemID || !stores.has(part.storeItemID.toLowerCase()))
  })) throw new Error('表单保护仅允许更新控件映射的 XML 值。')
  assertDocumentCustomXmlBindings(after)
  const snapshot = install === before ? cloneModel(before) : before
  if (install) Object.assign(install, after)
  noteRestrictedDocumentMutation(snapshot, install ?? after, 'form', actor, filled)
}
