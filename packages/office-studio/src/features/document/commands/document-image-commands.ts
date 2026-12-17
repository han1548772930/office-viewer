import { DocControlType, DocDrawingKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { arrangeDocumentImageOrder, documentImageEntries, documentImageEntryMetadata, normalizeDocumentImage, patchDocumentImage, setDocumentImageEntry, type DocumentImageArrange, type DocumentImagePatch } from '../images/document-image-model'
import { textTargets, createParagraph, clampPoint, collapsedSelection, findDocumentBlock, sameTarget, type DocumentImage, type DocumentSelection } from '../model/document-model'
import { documentContentControlOwnedBlockIds, resolveDocumentContentControlBlocks } from '../model/content-control-block-range'
import { reconcileDocumentContentControlBlockEdits } from '../model/content-control-block-edits'
import { getDocumentContentControls, validateDocumentContentControlRanges } from '../services/content-controls'
import { assertDocumentPermission, permissionTargetsForChangedBlocks, permissionTargetsForImage, type DocumentPermissionContext } from '../permissions/document-permissions'
import { assertDocumentTextSelectionEditable } from '../services/document-text-formatting'
import { reconcileDocumentDrawingOwners } from '../shapes/document-drawing-state'
import { synchronizeDocumentPictureControlImages } from '../services/document-image-controls'
import { alignDocumentImageBatch, assertDocumentImageBatchMembers, transformDocumentImageBatch,
  type DocumentImageAlign, type DocumentImageBatchMember, type DocumentImageBatchTransform } from '../images/document-image-batch'

export type DocumentImageTextMutation = (model: DocumentModel, selection: DocumentSelection, text: string) => DocumentSelection

export type DocumentImageObjectCommand =
  | { id: 'doc.command.update-image'; imageId: string; patch: DocumentImagePatch }
  | { id: 'doc.command.replace-image'; imageId: string; image: DocumentImage }
  | { id: 'doc.command.remove-image'; imageId: string }
  | { id: 'doc.command.reset-image-size'; imageId: string }
  | { id: 'doc.command.arrange-image'; imageId: string; arrange: DocumentImageArrange }
export type DocumentImageCommand = DocumentImageObjectCommand
  | ({ id: 'doc.command.arrange-images'; imageIds: string[] } & ({ arrange: DocumentImageArrange; zOrder?: never } | { arrange?: never; zOrder: number }))
  | { id: 'doc.command.align-images'; members: DocumentImageBatchMember[]; align: DocumentImageAlign }
  | { id: 'doc.command.transform-images'; members: DocumentImageBatchMember[]; transform: DocumentImageBatchTransform }
  | { id: 'doc.command.batch-images'; commands: DocumentImageObjectCommand[] }

export function isDocumentImageCommand(command: { id: string }): command is DocumentImageCommand {
  return ['doc.command.update-image', 'doc.command.replace-image', 'doc.command.remove-image', 'doc.command.reset-image-size', 'doc.command.arrange-image', 'doc.command.arrange-images',
    'doc.command.align-images', 'doc.command.transform-images', 'doc.command.batch-images'].includes(command.id)
}

function arrangeImages(candidate: DocumentModel, imageIds: string[], arrangement: DocumentImageArrange | number): void {
  const entries = documentImageEntries(candidate), first = entries.find(entry => entry.imageId === imageIds[0])
  if (!first) throw new RangeError('图片已删除或不属于当前内容区。')
  if (imageIds.some(id => !entries.some(entry => entry.imageId === id && entry.container === first.container))) throw new RangeError('图片排列需要同一容器中的对象。')
  for (const imageId of imageIds) assertDocumentImageEditable(candidate, imageId)
  const peers = entries.filter(entry => entry.container === first.container)
    .sort((left, right) => (left.image.layer ?? 0) - (right.image.layer ?? 0) || first.container.indexOf(left.block) - first.container.indexOf(right.block))
  const order = peers.map(peer => peer.imageId), arranged = arrangeDocumentImageOrder(order, imageIds, arrangement)
  if (arranged.every((id, index) => id === order[index])) return
  const byId = new Map(peers.map(peer => [peer.imageId, peer]))
  for (const [layer, id] of arranged.entries()) {
    const peer = byId.get(id)!
    if (peer.image.layer === layer) continue
    assertDocumentImageEditable(candidate, id)
    setDocumentImageEntry(peer, { ...peer.image, layer })
  }
}
export function assertDocumentImageEditable(model: DocumentModel, imageId: string, removing = false): void {
  const entry = documentImageEntries(model).find(entry => entry.imageId === imageId)
  if (!entry) throw new RangeError('图片已删除或不属于当前内容区。')
  if (entry.inline) assertDocumentTextSelectionEditable(model, {
    anchor: { ...entry.inline.target, offset: entry.inline.startOffset }, focus: { ...entry.inline.target, offset: entry.inline.endOffset } })
  for (const control of getDocumentContentControls(model)) {
    const owns = control.blockId === imageId || control.type === DocControlType.Picture && control.metadata?.pictureBlockId === imageId || control.blockRange
      && documentContentControlOwnedBlockIds(resolveDocumentContentControlBlocks(model, control.blockRange)).has(entry.block.id)
    if (owns && (['contentLocked', 'sdtContentLocked'].includes(control.lock ?? 'unlocked')
      || removing && ['controlLocked', 'sdtLocked'].includes(control.lock ?? 'unlocked'))) throw new Error('图片所属内容控件已锁定。')
  }
}

/** All object changes publish one transaction candidate through the editor history. */
export function executeDocumentImageCommand(model: DocumentModel, selection: DocumentSelection, command: DocumentImageCommand,
  context: DocumentPermissionContext, replaceText: DocumentImageTextMutation): DocumentSelection {
  if (command.id === 'doc.command.align-images' || command.id === 'doc.command.transform-images') {
    if (!Array.isArray(command.members)) throw new TypeError('图片几何操作需要当前排版快照。')
    assertDocumentImageBatchMembers(model, command.members)
    for (const member of command.members) {
      assertDocumentImageEditable(model, member.imageId)
      const targets = permissionTargetsForImage(model, member.imageId)
      assertDocumentPermission(model.permissionRules ?? [], context, 'view', targets)
      assertDocumentPermission(model.permissionRules ?? [], context, 'edit', targets)
    }
    const updates = command.id === 'doc.command.align-images' ? alignDocumentImageBatch(command.members, command.align)
      : transformDocumentImageBatch(command.members, command.transform)
    if (!updates.length) return selection
    return executeDocumentImageCommand(model, selection, { id: 'doc.command.batch-images', commands: updates.map(update => ({
      id: 'doc.command.update-image', imageId: update.imageId, patch: update.patch })) }, context, replaceText)
  }
  if (command.id === 'doc.command.batch-images') {
    if (!Array.isArray(command.commands) || !command.commands.length || command.commands.length > 1000
      || command.commands.some(item => !item || !['doc.command.update-image', 'doc.command.replace-image', 'doc.command.remove-image', 'doc.command.reset-image-size', 'doc.command.arrange-image']
        .includes(Reflect.get(item, 'id')))) throw new TypeError('图片批量操作无效。')
    const candidate = cloneModel(model)
    let current = selection
    for (const item of command.commands) current = executeDocumentImageCommand(candidate, current, item, context, replaceText)
    assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForChangedBlocks(model, candidate))
    Object.assign(model, candidate)
    return current
  }
  if (command.id === 'doc.command.arrange-images') {
    if (!Array.isArray(command.imageIds) || !command.imageIds.length || command.imageIds.length > 1000
      || command.zOrder !== undefined && (command.arrange !== undefined || typeof command.zOrder !== 'number' || !Number.isFinite(command.zOrder))) throw new TypeError('图片排列参数无效。')
    for (const id of command.imageIds) {
      const targets = permissionTargetsForImage(model, id)
      assertDocumentPermission(model.permissionRules ?? [], context, 'view', targets)
      assertDocumentPermission(model.permissionRules ?? [], context, 'edit', targets)
    }
    const candidate = cloneModel(model)
    arrangeImages(candidate, command.imageIds, command.zOrder ?? command.arrange!)
    synchronizeDocumentPictureControlImages(model, candidate)
    validateDocumentContentControlRanges(candidate)
    assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForChangedBlocks(model, candidate))
    Object.assign(model, candidate)
    return selection
  }
  return applySingleImageCommand(model, command, context, selection, replaceText)!
}

/** The owner has already resolved the note and isolated its block model. No
 * text position exists here, including during control range reconciliation. */
export function applyDocumentNoteImageCommand(model: DocumentModel, command: DocumentImageObjectCommand,
  context: DocumentPermissionContext): void {
  if (!command || !['doc.command.update-image', 'doc.command.replace-image', 'doc.command.remove-image',
    'doc.command.reset-image-size', 'doc.command.arrange-image'].includes(command.id) || textTargets(model).length) {
    throw new RangeError('纯图片注释需要单个图片对象命令。')
  }
  const entries = documentImageEntries(model).filter(entry => entry.imageId === command.imageId)
  if (entries.length !== 1 || entries[0]!.inline) throw new RangeError('注释图片不存在或身份不唯一。')
  if (model.drawingState?.groups.some(group => group.members.some(ref => ref.kind === DocDrawingKind.Image && ref.id === command.imageId))) {
    throw new RangeError('组合成员需要通过所属组合编辑。')
  }
  applySingleImageCommand(model, command, context)
}

function applySingleImageCommand(model: DocumentModel, command: DocumentImageObjectCommand, context: DocumentPermissionContext,
  selection?: DocumentSelection, replaceText?: DocumentImageTextMutation): DocumentSelection | undefined {
  if (typeof command.imageId !== 'string' || !command.imageId.trim()) throw new TypeError('图片身份无效。')
  assertDocumentImageEditable(model, command.imageId, command.id === 'doc.command.remove-image')
  const targets = permissionTargetsForImage(model, command.imageId)
  assertDocumentPermission(model.permissionRules ?? [], context, 'view', targets)
  assertDocumentPermission(model.permissionRules ?? [], context, 'edit', targets)
  const candidate = cloneModel(model), entry = documentImageEntries(candidate).find(entry => entry.imageId === command.imageId)!
  const old = entry.image
  let nextSelection = selection
  if (command.id === 'doc.command.remove-image') {
    if (entry.inline) {
      if (!selection || !replaceText) throw new RangeError('行内图片需要真实的文字选区。')
      const atom = entry.inline
      replaceText(candidate, { anchor: { ...atom.target, offset: atom.startOffset }, focus: { ...atom.target, offset: atom.endOffset } }, '')
      const transform = (point: DocumentSelection['focus']) => sameTarget(point, atom.target)
        ? { ...point, offset: point.offset <= atom.startOffset ? point.offset : Math.max(atom.startOffset, point.offset - (atom.endOffset - atom.startOffset)) } : point
      nextSelection = { ...selection, anchor: transform(selection.anchor), focus: transform(selection.focus) }
    } else {
      entry.container.splice(entry.container.indexOf(entry.block), 1)
      if (!entry.container.length) entry.container.push(createParagraph())
    }
  } else if (command.id === 'doc.command.update-image') {
    setDocumentImageEntry(entry, patchDocumentImage(old, command.patch))
    if (command.patch.wrappingStyle !== undefined) {
      const source = documentImageEntryMetadata(entry).univerBodyDrawingSource
      if (source && typeof source === 'object' && !Array.isArray(source)) Reflect.deleteProperty(source, 'layoutType')
    }
  }
  else if (command.id === 'doc.command.replace-image') {
    const prepared = normalizeDocumentImage(command.image)
    setDocumentImageEntry(entry, normalizeDocumentImage({ ...old, ...prepared, width: old.width, height: old.height,
      angle: old.angle ?? 0, flipX: old.flipX ?? false, flipY: old.flipY ?? false, wrappingStyle: old.wrappingStyle ?? 'inline', positionH: old.positionH, positionV: old.positionV,
      distances: old.distances, layer: old.layer, keepAspectRatio: old.keepAspectRatio, crop: { top: 0, right: 0, bottom: 0, left: 0 } }))
  } else if (command.id === 'doc.command.reset-image-size') {
    if (!old.intrinsicWidth || !old.intrinsicHeight) throw new RangeError('图片原始尺寸尚未读取。')
    setDocumentImageEntry(entry, normalizeDocumentImage({ ...old, width: old.intrinsicWidth, height: old.intrinsicHeight,
      angle: 0, flipX: false, flipY: false, crop: { top: 0, right: 0, bottom: 0, left: 0 } }))
  } else {
    arrangeImages(candidate, [command.imageId], command.arrange)
  }
  if (command.id === 'doc.command.remove-image' && !selection) reconcileDocumentDrawingOwners(model, candidate)
  synchronizeDocumentPictureControlImages(model, candidate)
  reconcileDocumentContentControlBlockEdits(model, candidate, selection ? { selection } : {})
  validateDocumentContentControlRanges(candidate)
  assertDocumentPermission(model.permissionRules ?? [], context, 'edit', permissionTargetsForChangedBlocks(model, candidate))
  Object.assign(model, candidate)
  if (!nextSelection) return undefined
  const focus = clampPoint(model, nextSelection.focus)
  return findDocumentBlock(model, nextSelection.anchor.cellBlockId ?? nextSelection.anchor.blockId)
    && findDocumentBlock(model, nextSelection.focus.cellBlockId ?? nextSelection.focus.blockId) ? nextSelection : collapsedSelection(focus)
}
