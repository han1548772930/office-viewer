import type { SpreadsheetSheet, WorkbookModel } from '../../domain/model'
import type { SheetShapePlacement } from '../../domain/sheet-shapes'
import { cloneModel } from '../../domain/serialization'
import { drawingAffineFromFrame, drawingAffineWithFrame, type DrawingAffineBounds } from '../../domain/drawing-affine'
import { EmbedError, EmbedErrorCode, FEmbedHostSurface, type EmbedHostContext, type OfficeEmbedDescriptor,
  type OfficeEmbedPlacement, type OfficeEmbedPlacementInput } from '../../domain/office-embed'
import { OFFICE_EMBEDDED_DOC_BLOCK, OFFICE_EMBEDDED_SHEET_DRAWING, OFFICE_EMBEDDED_SHEET_TAB,
  readOfficeEmbeddedSheetDrawing, readOfficeEmbeddedSheetTab, type OfficeEmbeddedAnchor } from '../../domain/office-embedded-anchor'
import { findDocumentBlock, findDocumentBlockContainer, createParagraph, runText, textTargets } from '../document/model/document-model'
import { documentEditingBlockHost } from '../document/model/document-block-host'
import { documentEmbeddedCarrier } from '../document/services/document-embedded-carriers'
import { applyDocumentBlockHostModel, documentModelForBlockHost } from '../document/services/document-block-host'
import { replaceSelectionText } from '../document/commands/document-commands'
import { documentPublicBodyIndex, documentSelectionAtPublicBodyRange } from '../../api/document-public-body'
import { insertDocumentBlocksAtPoint } from '../document/services/document-block-insertion'
import { assertDocumentPermission, permissionTargetsForSelection } from '../document/permissions/document-permissions'
import { canEditProtectedRanges, canEditWorksheetProtection, canViewWorksheetProtection } from '../sheet-protection/range-protection'
import { createBlankSheet } from '../../domain/model'
import { createUniqueSheetName, validateSheetName } from '../sheet-workbench/sheet-workbench'
import { sheetClipboardObjectAxes, sheetClipboardObjectRange } from '../sheet-workbench/sheet-clipboard-object-geometry'
import { createSheetShape } from '../sheet-shapes/sheet-shape-authoring'
import { sheetShapeDrawingGeometry, sheetShapeFrame, sheetShapePlacementFromGeometry, sheetShapeWithDrawingGeometry,
  sheetShapeWithPlacement } from '../sheet-shapes/sheet-shape-placement'
import type { OfficeStudio } from '../../api/office-studio'
import type { OfficeEmbedHostModel } from './office-embed-model'
import { normalizeOfficeResourceRef } from './office-resource-ref'
import { sheetEmbeddingHostPolicy, type SheetEmbeddingHostPolicy } from '../sheet-workbench/sheet-embedding-host-policy'

export interface OfficeEmbedHostContextInput {
  startIndex?: number; componentKey?: string; interactionMode?: 'block' | 'inline'
  sheetIndex?: number; sheetName?: string; subUnitId?: string; placement?: OfficeEmbedPlacementInput
  allowTransform?: boolean; resizeBehavior?: 'free' | 'aspect-ratio' | 'height-auto' | 'disabled'
  aspectRatio?: number; runtimeMountMode?: 'always' | 'stage2'
}
const contextFields = {
  [FEmbedHostSurface.DocBlock]: ['startIndex', 'componentKey', 'interactionMode'],
  [FEmbedHostSurface.SheetTab]: ['sheetIndex', 'sheetName'],
  [FEmbedHostSurface.SheetFloating]: ['subUnitId', 'placement', 'componentKey', 'allowTransform', 'resizeBehavior', 'aspectRatio', 'runtimeMountMode'],
} as const
export function normalizeEmbedHostContext(entry: OfficeEmbedDescriptor['entry'], input?: OfficeEmbedHostContextInput): OfficeEmbedHostContextInput {
  if (input === undefined) return {}
  if (!input || typeof input !== 'object' || Array.isArray(input) || Object.keys(input).some(key => !contextFields[entry].some(field => field === key))) {
    throw new EmbedError(EmbedErrorCode.HostContextInvalid, { entry })
  }
  for (const key of ['startIndex', 'sheetIndex'] as const) if (input[key] !== undefined
    && (!Number.isSafeInteger(input[key]) || input[key]! < 0)) throw new EmbedError(EmbedErrorCode.HostContextInvalid, { key })
  for (const key of ['componentKey', 'sheetName', 'subUnitId'] as const) if (input[key] !== undefined && typeof input[key] !== 'string') {
    throw new EmbedError(EmbedErrorCode.HostContextInvalid, { key })
  }
  if (input.interactionMode !== undefined && !['block', 'inline'].includes(input.interactionMode)
    || input.allowTransform !== undefined && typeof input.allowTransform !== 'boolean'
    || input.resizeBehavior !== undefined && !['free', 'aspect-ratio', 'height-auto', 'disabled'].includes(input.resizeBehavior)
    || input.runtimeMountMode !== undefined && !['always', 'stage2'].includes(input.runtimeMountMode)
    || input.aspectRatio !== undefined && (!Number.isFinite(input.aspectRatio) || input.aspectRatio <= 0)) {
    throw new EmbedError(EmbedErrorCode.HostContextInvalid, { entry })
  }
  return cloneModel(input)
}
export function embedAnchor(descriptor: OfficeEmbedDescriptor): OfficeEmbeddedAnchor {
  const ref = normalizeOfficeResourceRef(descriptor.source.ref)
  return { version: 1, embeddingId: descriptor.embedId, childId: descriptor.childUnitId
    ?? ref.unit.selector,
    source: cloneModel(descriptor.source), interaction: descriptor.mode ?? 'interactive',
    ...(descriptor.sourceMeta ? { sourceMeta: cloneModel(descriptor.sourceMeta) } : {}),
    ...(descriptor.displayTarget ? { displayTarget: cloneModel(descriptor.displayTarget) } : {}) }
}
export function resolveOfficeEmbedContext(model: OfficeEmbedHostModel, descriptor: OfficeEmbedDescriptor): EmbedHostContext {
  const unresolved: EmbedHostContext = { resolved: false, entry: descriptor.entry }
  if (descriptor.lifecycle === 'soft-deleted') return unresolved
  if (model.kind === 'document' && descriptor.entry === FEmbedHostSurface.DocBlock) {
    const carrier = documentEmbeddedCarrier(model, descriptor.hostAnchorId)
    if (!carrier || carrier.anchor.embeddingId !== descriptor.embedId) return unresolved
    const index = documentPublicBodyIndex(model, documentEditingBlockHost(model) ? undefined : carrier.host)
    const marker = index.data.body.customBlocks?.find(value => value.blockId === carrier.block.id
      || carrier.run && value.officeStudio && typeof value.officeStudio === 'object'
        && 'runId' in value.officeStudio && value.officeStudio.runId === carrier.run.id)
    const block = findDocumentBlock(index.model, carrier.block.id)
    const container = block && findDocumentBlockContainer(index.model, block.id)
    return marker && block && container ? { resolved: true, entry: descriptor.entry, blockId: block.id,
      startIndex: marker.startIndex, index: container.indexOf(block) } : unresolved
  }
  if (model.kind === 'workbook' && descriptor.entry === FEmbedHostSurface.SheetTab) {
    const index = model.sheets.findIndex(sheet => sheet.id === descriptor.hostAnchorId)
    const sheet = model.sheets[index]
    return sheet && readOfficeEmbeddedSheetTab(sheet.metadata)?.embeddingId === descriptor.embedId
      ? { resolved: true, entry: descriptor.entry, subUnitId: sheet.id, index, name: sheet.name } : unresolved
  }
  if (model.kind === 'workbook' && descriptor.entry === FEmbedHostSurface.SheetFloating) {
    for (const sheet of model.sheets) {
      const shape = sheet.shapes?.find(shape => shape.id === descriptor.hostAnchorId)
      if (!shape || readOfficeEmbeddedSheetDrawing(shape.metadata)?.embeddingId !== descriptor.embedId) continue
      const axes = sheetClipboardObjectAxes(model, sheet)
      return { resolved: true, entry: descriptor.entry, subUnitId: sheet.id,
        bounds: sheetShapeFrame(shape, axes), placement: publicEmbedPlacement(shape.placement ?? sheetShapePlacementFromGeometry(shape.geometry, 'position', axes)) }
    }
  }
  return unresolved
}
export function publicEmbedPlacement(placement: SheetShapePlacement): OfficeEmbedPlacement {
  return placement.kind === 'position' ? { ...placement, kind: '0' } : placement.kind === 'both' ? { ...placement, kind: '1' } : { ...placement, kind: '2' }
}
function internalEmbedPlacement(input: OfficeEmbedPlacementInput, model: WorkbookModel, sheet: SpreadsheetSheet): SheetShapePlacement {
  if (!input || typeof input !== 'object' || !['0', '1', '2'].includes(input.kind)) throw new EmbedError(EmbedErrorCode.HostContextInvalid, { field: 'placement' })
  const kind = input.kind === '0' ? 'position' : input.kind === '1' ? 'both' : 'none'
  if ('bounds' in input) {
    if (Object.keys(input).some(key => key !== 'kind' && key !== 'bounds')) throw new EmbedError(EmbedErrorCode.HostContextInvalid, { field: 'placement' })
    return sheetShapePlacementFromGeometry(drawingAffineFromFrame(input.bounds), kind, sheetClipboardObjectAxes(model, sheet))
  }
  const allowed = input.kind === '2' ? ['kind', 'left', 'top', 'width', 'height'] : input.kind === '1' ? ['kind', 'from', 'to'] : ['kind', 'from', 'width', 'height']
  if (Object.keys(input).some(key => !allowed.includes(key))) throw new EmbedError(EmbedErrorCode.HostContextInvalid, { field: 'placement' })
  return input.kind === '0' ? { ...cloneModel(input), kind: 'position' } : input.kind === '1' ? { ...cloneModel(input), kind: 'both' } : { ...cloneModel(input), kind: 'none' }
}

export function createOfficeEmbedAnchor(studio: OfficeStudio, model: OfficeEmbedHostModel, descriptor: OfficeEmbedDescriptor, context: OfficeEmbedHostContextInput): void {
  const anchor = embedAnchor(descriptor)
  if (model.kind === 'document' && descriptor.entry === FEmbedHostSurface.DocBlock) {
    const index = documentPublicBodyIndex(model), start = context.startIndex ?? Math.max(0, index.data.body.dataStream.length - 2)
    const selection = documentSelectionAtPublicBodyRange(model, start, start)
    if (!selection || start > index.data.body.dataStream.length - 2 || findDocumentBlock(model, descriptor.hostAnchorId)) {
      throw new EmbedError(EmbedErrorCode.HostContextInvalid, { startIndex: start })
    }
    assertDocumentPermission(model.permissionRules ?? [], { documentId: model.id!, userId: studio.currentUserId, readOnly: studio.isReadOnly }, 'edit', permissionTargetsForSelection(model, selection))
    const point = selection.focus, blockId = point.cellBlockId ?? point.blockId, prefix = findDocumentBlock(model, blockId)
    if (!prefix) throw new EmbedError(EmbedErrorCode.HostContextInvalid)
    const block = createParagraph('\uFFFC'); block.id = descriptor.hostAnchorId
    block.metadata = { [OFFICE_EMBEDDED_DOC_BLOCK]: anchor,
      univerBodyCustomBlock: { componentKey: context.componentKey, interactionMode: context.interactionMode ?? 'block' } }
    if (point.offset === 0) {
      const container = findDocumentBlockContainer(model, prefix.id)!
      container.splice(container.indexOf(prefix), 0, block)
    } else {
      const terminated = Reflect.get(prefix.metadata.univerBodyParagraphSource ?? {}, 'terminated')
      const paragraphSource = prefix.metadata.univerBodyParagraphSource === undefined ? undefined : cloneModel(prefix.metadata.univerBodyParagraphSource)
      const result = insertDocumentBlocksAtPoint(model, point, [block]), tailId = result.selection.focus.cellBlockId ?? result.selection.focus.blockId
      prefix.metadata.univerBodyParagraphSource = { ...(prefix.metadata.univerBodyParagraphSource as Record<string, unknown> ?? {}), terminated: false }
      block.metadata.officeEmbedSplit = { prefixId: prefix.id, tailId, terminated, paragraphSource }
      const tail = findDocumentBlock(model, tailId)
      if (tail) tail.metadata.univerBodyParagraphSource = { terminated: terminated !== false }
    }
    return
  }
  if (model.kind === 'workbook' && descriptor.entry === FEmbedHostSurface.SheetTab) {
    const index = context.sheetIndex ?? model.sheets.length
    if (index > model.sheets.length || model.sheets.some(sheet => sheet.id === descriptor.hostAnchorId)) throw new EmbedError(EmbedErrorCode.HostContextInvalid)
    const name = context.sheetName ?? createUniqueSheetName(model.sheets, '嵌入文档')
    const validation = validateSheetName(name, model.sheets)
    if (!validation.valid) throw new EmbedError(EmbedErrorCode.HostContextInvalid, validation.message)
    const sheet = createBlankSheet(name); sheet.id = descriptor.hostAnchorId; sheet.rowCount = 1; sheet.columnCount = 1; sheet.showGridlines = false
    sheet.metadata = { ...sheet.metadata, [OFFICE_EMBEDDED_SHEET_TAB]: anchor }
    model.sheets.splice(index, 0, sheet)
    return
  }
  if (model.kind === 'workbook' && descriptor.entry === FEmbedHostSurface.SheetFloating) {
    const sheet = model.sheets.find(sheet => sheet.id === (context.subUnitId ?? model.activeSheetId))
    if (!sheet || sheet.shapes?.some(shape => shape.id === descriptor.hostAnchorId)) throw new EmbedError(EmbedErrorCode.HostContextInvalid)
    const axes = sheetClipboardObjectAxes(model, sheet)
    const placement = internalEmbedPlacement(context.placement ?? { kind: '0', bounds: { left: 88, top: 44, width: 640, height: 360 } }, model, sheet)
    let shape = createSheetShape(sheet.id, { id: descriptor.hostAnchorId, preset: 'rect', width: 640, height: 360 })
    shape = sheetShapeWithPlacement(shape, placement, axes)
    if (context.resizeBehavior === 'aspect-ratio' && context.aspectRatio !== undefined) {
      const frame = sheetShapeFrame(shape, axes)
      shape = sheetShapeWithDrawingGeometry(shape, drawingAffineWithFrame(sheetShapeDrawingGeometry(shape, axes),
        normalizeEmbedBounds(frame, context)), axes)
    }
    assertEmbedSheetEdit(studio, model, sheet, sheetShapeFrame(shape, axes))
    shape.metadata = { ...shape.metadata, [OFFICE_EMBEDDED_SHEET_DRAWING]: anchor, officeEmbedHostContext: cloneModel(context) }
    sheet.shapes = [...(sheet.shapes ?? []), shape]
    return
  }
  throw new EmbedError(EmbedErrorCode.CapabilityNotSupported, { hostType: descriptor.hostType, childType: descriptor.childType, entry: descriptor.entry })
}
export function assertEmbedSheetEdit(studio: OfficeStudio, model: WorkbookModel, sheet: SpreadsheetSheet, bounds?: DrawingAffineBounds): void {
  const ranges = bounds ? [sheetClipboardObjectRange(model, sheet.id, bounds)] : [{ startRow: 0, endRow: 1_048_575, startCol: 0, endCol: 16_383 }]
  if (!canViewWorksheetProtection(sheet, studio.currentUserId) || !canEditWorksheetProtection(sheet, studio.currentUserId)
    || !canEditProtectedRanges(sheet, ranges, studio.currentUserId)) throw new Error('当前用户没有修改嵌入宿主的权限。')
}
export function updateOfficeEmbedAnchor(studio: OfficeStudio, model: OfficeEmbedHostModel, descriptor: OfficeEmbedDescriptor,
  update: (anchor: OfficeEmbeddedAnchor) => OfficeEmbeddedAnchor): void {
  if (model.kind === 'document' && !documentEditingBlockHost(model)) {
    const host = documentEmbeddedCarrier(model, descriptor.hostAnchorId)?.host
    if (host) {
      const scoped = documentModelForBlockHost(model, host, true)
      updateOfficeEmbedAnchor(studio, scoped, descriptor, update)
      applyDocumentBlockHostModel(model, host, scoped)
      return
    }
  }
  const context = resolveOfficeEmbedContext(model, descriptor)
  if (!context.resolved) throw new EmbedError(EmbedErrorCode.HostContextInvalid, { embedId: descriptor.embedId })
  if (model.kind === 'document' && context.entry === FEmbedHostSurface.DocBlock) {
    const block = findDocumentBlock(model, context.blockId)!
    assertDocumentPermission(model.permissionRules ?? [], { documentId: model.id!, userId: studio.currentUserId, readOnly: studio.isReadOnly }, 'edit', [{ scope: 'paragraph', id: block.id }])
    const carrier = documentEmbeddedCarrier(model, descriptor.hostAnchorId)!
    carrier.metadata[carrier.key] = update(carrier.anchor)
  } else if (model.kind === 'workbook' && context.entry !== FEmbedHostSurface.DocBlock) {
    const sheet = model.sheets.find(sheet => sheet.id === context.subUnitId)!
    assertEmbedSheetEdit(studio, model, sheet, context.entry === FEmbedHostSurface.SheetFloating ? context.bounds : undefined)
    if (context.entry === FEmbedHostSurface.SheetTab) sheet.metadata = { ...sheet.metadata, [OFFICE_EMBEDDED_SHEET_TAB]: update(readOfficeEmbeddedSheetTab(sheet.metadata)!) }
    else {
      const shape = sheet.shapes!.find(shape => shape.id === descriptor.hostAnchorId)!
      shape.metadata = { ...shape.metadata, [OFFICE_EMBEDDED_SHEET_DRAWING]: update(readOfficeEmbeddedSheetDrawing(shape.metadata)!) }
    }
  }
}
export function removeOfficeEmbedAnchor(studio: OfficeStudio, model: OfficeEmbedHostModel, descriptor: OfficeEmbedDescriptor): void {
  if (model.kind === 'document' && !documentEditingBlockHost(model)) {
    const host = documentEmbeddedCarrier(model, descriptor.hostAnchorId)?.host
    if (host) {
      const scoped = documentModelForBlockHost(model, host, true)
      removeOfficeEmbedAnchor(studio, scoped, descriptor)
      applyDocumentBlockHostModel(model, host, scoped)
      return
    }
  }
  const context = resolveOfficeEmbedContext(model, descriptor)
  if (!context.resolved) return
  updateOfficeEmbedAnchor(studio, model, descriptor, anchor => anchor)
  if (model.kind === 'document' && context.entry === FEmbedHostSurface.DocBlock) {
    const carrier = documentEmbeddedCarrier(model, descriptor.hostAnchorId)!
    if (carrier.run) {
      const target = textTargets(model).find(target => (target.cellBlockId ?? target.blockId) === carrier.block.id)
      if (!target) throw new EmbedError(EmbedErrorCode.HostContextInvalid)
      const selection = { anchor: { ...target, offset: carrier.startOffset },
        focus: { ...target, offset: carrier.startOffset + carrier.run.text.length } }
      assertDocumentPermission(model.permissionRules ?? [], { documentId: model.id!, userId: studio.currentUserId,
        readOnly: studio.isReadOnly }, 'edit', permissionTargetsForSelection(model, selection))
      replaceSelectionText(model, selection, '')
      return
    }
    const block = findDocumentBlock(model, context.blockId)!, container = findDocumentBlockContainer(model, block.id)!
    const index = container.indexOf(block), split = block.metadata.officeEmbedSplit
    const prefix = container[index - 1], tail = container[index + 1]
    if (split && typeof split === 'object' && prefix && tail
      && Reflect.get(split, 'prefixId') === prefix.id && Reflect.get(split, 'tailId') === tail.id) {
      const targets = textTargets(model), from = targets.find(target => (target.cellBlockId ?? target.blockId) === prefix.id)
      const to = targets.find(target => (target.cellBlockId ?? target.blockId) === tail.id)
      if (!from || !to) throw new EmbedError(EmbedErrorCode.HostContextInvalid, { reason: 'split paragraphs are not editable' })
      const selection = { anchor: { ...from, offset: runText(prefix.runs).length }, focus: { ...to, offset: 0 } }
      assertDocumentPermission(model.permissionRules ?? [], { documentId: model.id!, userId: studio.currentUserId, readOnly: studio.isReadOnly }, 'edit', permissionTargetsForSelection(model, selection))
      // Use the ordinary text mutation so fields, controls, bookmarks, comments
      // and note boundaries move with the surviving paragraph in one history.
      replaceSelectionText(model, selection, '')
      if (Object.hasOwn(split, 'paragraphSource')) {
        const source = Reflect.get(split, 'paragraphSource')
        if (source === undefined) delete prefix.metadata.univerBodyParagraphSource
        else prefix.metadata.univerBodyParagraphSource = cloneModel(source)
      } else {
        const source = { ...(prefix.metadata.univerBodyParagraphSource as Record<string, unknown> ?? {}) }
        const terminated = Reflect.get(split, 'terminated')
        if (terminated === undefined) delete source.terminated
        else source.terminated = terminated
        prefix.metadata.univerBodyParagraphSource = source
      }
    } else container.splice(index, 1)
    if (!container.length) container.push(createParagraph())
  } else if (model.kind === 'workbook' && context.entry !== FEmbedHostSurface.DocBlock) {
    const sheet = model.sheets.find(sheet => sheet.id === context.subUnitId)!
    if (context.entry === FEmbedHostSurface.SheetTab) {
      const next = model.sheets.find(candidate => candidate.id !== sheet.id && candidate.visible !== false
        && canViewWorksheetProtection(candidate, studio.currentUserId))
      if (!next) throw new EmbedError(EmbedErrorCode.HostContextInvalid, { reason: 'last viewable sheet' })
      model.sheets.splice(model.sheets.indexOf(sheet), 1)
      if (model.activeSheetId === sheet.id) model.activeSheetId = next.id
    } else sheet.shapes = sheet.shapes!.filter(shape => shape.id !== descriptor.hostAnchorId)
  }
}
export function setOfficeEmbedPlacement(studio: OfficeStudio, model: OfficeEmbedHostModel, descriptor: OfficeEmbedDescriptor, input: OfficeEmbedPlacementInput): void {
  const context = resolveOfficeEmbedContext(model, descriptor)
  if (model.kind !== 'workbook' || !context.resolved || context.entry !== FEmbedHostSurface.SheetFloating) throw new EmbedError(EmbedErrorCode.CapabilityNotSupported)
  const sheet = model.sheets.find(sheet => sheet.id === context.subUnitId)!, shape = sheet.shapes!.find(shape => shape.id === descriptor.hostAnchorId)!
  const axes = sheetClipboardObjectAxes(model, sheet)
  let next = sheetShapeWithPlacement(shape, internalEmbedPlacement(input, model, sheet), axes)
  const policy = sheetEmbeddingHostPolicy(shape), bounds = normalizeEmbedBounds(sheetShapeFrame(next, axes), policy)
  next = sheetShapeWithDrawingGeometry(next, drawingAffineWithFrame(sheetShapeDrawingGeometry(next, axes), bounds), axes)
  assertEmbedTransformPolicy(context.bounds, bounds, policy)
  assertEmbedSheetEdit(studio, model, sheet, context.bounds)
  assertEmbedSheetEdit(studio, model, sheet, bounds)
  sheet.shapes![sheet.shapes!.indexOf(shape)] = next
}
export function setOfficeEmbedBounds(studio: OfficeStudio, model: OfficeEmbedHostModel, descriptor: OfficeEmbedDescriptor, bounds: DrawingAffineBounds): void {
  const context = resolveOfficeEmbedContext(model, descriptor)
  if (model.kind !== 'workbook' || !context.resolved || context.entry !== FEmbedHostSurface.SheetFloating) throw new EmbedError(EmbedErrorCode.CapabilityNotSupported)
  const sheet = model.sheets.find(sheet => sheet.id === context.subUnitId)!, shape = sheet.shapes!.find(shape => shape.id === descriptor.hostAnchorId)!
  const axes = sheetClipboardObjectAxes(model, sheet), projected = sheetShapeDrawingGeometry(shape, axes)
  const policy = sheetEmbeddingHostPolicy(shape), normalized = normalizeEmbedBounds(bounds, policy)
  assertEmbedTransformPolicy(context.bounds, normalized, policy)
  const next = sheetShapeWithDrawingGeometry(shape, drawingAffineWithFrame(projected, normalized), axes)
  assertEmbedSheetEdit(studio, model, sheet, context.bounds); assertEmbedSheetEdit(studio, model, sheet, normalized)
  sheet.shapes![sheet.shapes!.indexOf(shape)] = next
}
function normalizeEmbedBounds(bounds: DrawingAffineBounds, policy?: Partial<Pick<SheetEmbeddingHostPolicy, 'resizeBehavior' | 'aspectRatio'>>): DrawingAffineBounds {
  drawingAffineFromFrame(bounds)
  return policy?.resizeBehavior === 'aspect-ratio' && policy.aspectRatio !== undefined
    ? { ...bounds, height: bounds.width / policy.aspectRatio } : bounds
}
function assertEmbedTransformPolicy(before: DrawingAffineBounds, after: DrawingAffineBounds, policy?: SheetEmbeddingHostPolicy): void {
  if (!policy) return
  const equal = (a: number, b: number) => Math.abs(a - b) <= 1e-7 * Math.max(1, Math.abs(a), Math.abs(b))
  const resized = !equal(before.width, after.width) || !equal(before.height, after.height)
  if (!policy.allowTransform && (resized || !equal(before.left, after.left) || !equal(before.top, after.top))
    || resized && policy.resizeBehavior === 'disabled'
    || policy.resizeBehavior === 'height-auto' && !equal(before.height, after.height)
    || resized && policy.resizeBehavior === 'aspect-ratio' && !equal(after.width / after.height, policy.aspectRatio ?? before.width / before.height)) {
    throw new EmbedError(EmbedErrorCode.HostContextInvalid, { reason: 'floating host transform policy' })
  }
}
