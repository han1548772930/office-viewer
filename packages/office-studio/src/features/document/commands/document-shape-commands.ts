import { DocWrapStyle } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import type { DocumentDrawingShapeDTO, DocumentShapeCreateInput, DocumentShapePlacement } from '../../../domain/document-shapes'
import type { DrawingAffineGeometry } from '../../../domain/drawing-affine'
import type { SheetShapeData, SheetSmartArtData } from '../../../domain/sheet-shapes'
import { drawingAffineFromFrame } from '../../../domain/drawing-affine'
import { cloneModel } from '../../../domain/serialization'
import { normalizeShapeRenderInput, normalizeSheetShapeData } from '../../sheet-shapes/sheet-shape-model'
import { SHEET_SHAPE_CATALOG, sheetShapeDefaultData } from '../../sheet-shapes/sheet-shape-catalog'
import { mergeSheetShapeData } from '../../sheet-shapes/sheet-shape-authoring'
import { applySheetSmartArtOperation, layoutSheetSmartArt, type SheetSmartArtOperation } from '../../sheet-shapes/sheet-smart-art'
import { sheetSmartArtThemeFromShape } from '../../sheet-shapes/sheet-smart-art-theme'
import { sheetSmartArtStableId } from '../../sheet-shapes/sheet-smart-art-id'
import { DOCUMENT_SHAPE_ATOM, documentShapePlaceholderIndex, reconcileDocumentShapesAfterTextEdit, setDocumentShapeAtom } from '../shapes/document-shape-anchors'
import { normalizeDocumentShape, normalizeDocumentShapes, normalizeDocumentShapePlacement } from '../shapes/document-shape-model'
import { documentShapeMutationPermissionTargets, documentShapePermissionTargets } from '../shapes/document-shape-permissions'
import { assertDocumentPermission, permissionTargetsForChangedBlocks, permissionTargetsForSelection, type DocumentPermissionContext } from '../permissions/document-permissions'
import { assertDocumentWatermarkJson } from '../watermark/document-watermark-model'
import { assertDocumentTextSelectionEditable } from '../services/document-text-formatting'
import { documentEditingBlockHost, sameDocumentBlockHost } from '../model/document-block-host'
import { documentId, collapsedSelection, findDocumentBlock, runText, textTargets, type DocumentSelection, type RunPatch } from '../model/document-model'
import { isDocumentTextBoundary } from '../model/document-story'
import { arrangeDocumentImageOrder } from '../images/document-image-model'
import { documentDrawingLeafOwners } from '../shapes/document-drawing-state'
import { drawingRefKey } from '../../drawing-groups/drawing-group-model'
import { sheetSmartArtPresentationShapes } from '../../sheet-shapes/sheet-smart-art-presentation'

export interface DocumentShapePatch {
  source?: DocumentDrawingShapeDTO['source']
  shapeData?: SheetShapeData
  geometry?: DrawingAffineGeometry
  name?: string
  description?: string
  visible?: boolean
  selectable?: boolean
  metadata?: Record<string, unknown>
  clear?: Array<'name' | 'description' | 'metadata' | 'shapeData'>
}
export type DocumentShapeCommand =
  | ({ id: 'doc.command.insert-shape'; shapeId?: string } & Omit<DocumentShapeCreateInput, 'id'>)
  | { id: 'doc.command.update-shape-data'; shapeId: string; shapeType?: string; shapeData?: unknown; replaceShapeData?: boolean; patch?: DocumentShapePatch; placement?: DocumentShapePlacement }
  | { id: 'doc.command.update-shape-placement'; shapeId: string; placement: DocumentShapePlacement }
  | { id: 'doc.command.remove-shapes'; shapeIds: string[] }
  | { id: 'doc.command.arrange-shapes'; shapeIds: string[]; arrange: 'front' | 'forward' | 'backward' | 'back'; zOrder?: number }
  | { id: 'doc.command.convert-smart-art'; shapeId: string; shapeIds: string[]; groupId?: string }
  | { id: 'doc.command.smart-art'; shapeId: string; operation: SheetSmartArtOperation; prepared?: { authorSignature: string; operationSignature: string; themeSignature: string; data: SheetSmartArtData } }

export const DOCUMENT_SHAPE_COMMAND_IDS = ['doc.command.insert-shape','doc.command.update-shape-data','doc.command.update-shape-placement','doc.command.remove-shapes','doc.command.arrange-shapes','doc.command.convert-smart-art','doc.command.smart-art'] as const
export function isDocumentShapeCommand(command: { id: string }): command is DocumentShapeCommand { return (DOCUMENT_SHAPE_COMMAND_IDS as readonly string[]).includes(command.id) }
export type DocumentShapeTextMutation = (model: DocumentModel, selection: DocumentSelection, text: string, marks?: RunPatch) => DocumentSelection

function anchorSelection(model: DocumentModel, input: DocumentShapeCreateInput): DocumentSelection {
  const anchor = input.placement.anchor, block = findDocumentBlock(model, anchor.paragraphId)
  const target = textTargets(model).find(target => (target.cellBlockId ?? target.blockId) === anchor.paragraphId)
  if (!block || !target) throw new RangeError('形状需要所属内容区的真实文字段落。')
  if (anchor.segmentId && !documentEditingBlockHost(model)) throw new RangeError('形状公开内容区必须先解析为真实宿主。')
  const size = runText(block.runs).length, offset = anchor.position === 'paragraph-start' ? 0 : anchor.position === 'offset' ? anchor.offset : size
  if (anchor.position !== undefined && !['paragraph-start','paragraph-end','offset'].includes(anchor.position) || typeof offset !== 'number'
    || !isDocumentTextBoundary(runText(block.runs), offset) || anchor.position !== 'offset' && anchor.offset !== undefined) throw new RangeError('形状段落内锚点或 UTF-16 边界无效。')
  return collapsedSelection({ ...target, offset })
}
export function assertDocumentShapeEditable(model: DocumentModel, shapeId: string, context: DocumentPermissionContext): DocumentDrawingShapeDTO {
  const shape = model.shapes?.find(shape => shape.id === shapeId), placeholder = documentShapePlaceholderIndex(model).get(shapeId)
  if (!shape || !placeholder) throw new RangeError('形状已删除或不属于当前内容区。')
  const target = textTargets(model).find(target => (target.cellBlockId ?? target.blockId) === placeholder.paragraph.id)
  if (!target) throw new RangeError('形状锚点不是可编辑段落。')
  assertDocumentTextSelectionEditable(model, { anchor: { ...target, offset: placeholder.offset }, focus: { ...target, offset: placeholder.offset + 1 } })
  const targets = documentShapePermissionTargets(model, shapeId)
  assertDocumentPermission(model.permissionRules ?? [], context, 'view', targets); assertDocumentPermission(model.permissionRules ?? [], context, 'edit', targets)
  return shape
}
/** All shape edits share the complete document candidate, span transformer,
 * permissions and history. This planner never publishes a second model. */
export function executeDocumentShapeCommand(model: DocumentModel, selection: DocumentSelection, command: DocumentShapeCommand,
  context: DocumentPermissionContext, replaceText: DocumentShapeTextMutation): DocumentSelection {
  assertDocumentWatermarkJson(command, true, 32 * 1024 * 1024)
  command = JSON.parse(JSON.stringify(command)) as DocumentShapeCommand
  const candidate = cloneModel(model); let nextSelection = selection
  if (command.id === 'doc.command.insert-shape') {
    const shapeId = command.shapeId ?? documentId('shape')
    if (candidate.shapes?.some(shape => shape.id === shapeId)) throw new RangeError('形状标识已存在。')
    const selected = anchorSelection(candidate, command), floating = command.placement.wrappingStyle !== DocWrapStyle.Inline
    assertDocumentTextSelectionEditable(candidate, selected)
    const targets = permissionTargetsForSelection(candidate, selected)
    assertDocumentPermission(candidate.permissionRules ?? [], context, 'view', targets)
    assertDocumentPermission(candidate.permissionRules ?? [], context, 'edit', targets)
    if (!floating && command.placement.position !== undefined) throw new RangeError('行内形状不能指定浮动位置。')
    const verticalReference = command.placement.position?.verticalRelativeFrom
    if (verticalReference !== undefined && verticalReference !== 0 && verticalReference !== 1) throw new RangeError('文档形状垂直定位基准无效。')
    const type = command.shapeType ?? (command.source?.kind === 'preset' ? command.source.preset : 'rect')
    const entry = SHEET_SHAPE_CATALOG.flatMap(group => group.entries).find(entry => entry.preset === type)
    const shapeData: SheetShapeData = command.shapeData ?? (entry ? sheetShapeDefaultData(entry) : { version: 1 })
    const pending = { version: 1, shapeId, runId: 'pending-shape-insertion' }
    nextSelection = replaceText(candidate, selected, DOCUMENT_SHAPE_ATOM, { metadata: { shapeAtom: pending } })
    const paragraph = findDocumentBlock(candidate, selected.focus.cellBlockId ?? selected.focus.blockId)!
    const run = paragraph.runs.find(run => run.text === DOCUMENT_SHAPE_ATOM && run.metadata?.shapeAtom && Reflect.get(run.metadata.shapeAtom, 'shapeId') === shapeId)
    if (!run) throw new RangeError('形状没有在目标段落创建独立的占位字符。')
    setDocumentShapeAtom(run, shapeId)
    const width = command.transform?.width ?? 160, height = command.transform?.height ?? 96
    const host = candidate.metadata?.documentEditingBlockSourceHost ?? documentEditingBlockHost(candidate)
    const shape = normalizeDocumentShape(JSON.parse(JSON.stringify({ id: shapeId, source: command.source ?? { kind: 'preset', preset: type }, shapeData,
      geometry: drawingAffineFromFrame({ left: 0, top: 0, width, height }, command.transform?.rotation ?? 0),
      name: command.name, description: command.description, visible: command.visible, selectable: command.selectable, metadata: command.metadata,
      placement: { anchor: { paragraphId: paragraph.id, runId: run.id }, ...(host ? { host } : {}), wrappingStyle: command.placement.wrappingStyle,
        ...(floating ? { positionH: { relativeFrom: 0, posOffset: command.placement.position?.horizontalOffset ?? 0 },
          positionV: { relativeFrom: verticalReference ?? 1, posOffset: command.placement.position?.verticalOffset ?? 0 } } : {}) } })))
    candidate.shapes = [...(candidate.shapes ?? []), shape]
  } else if (command.id === 'doc.command.convert-smart-art') {
    const parent = assertDocumentShapeEditable(candidate, command.shapeId, context)
    if (!parent.shapeData?.smartArt) throw new RangeError('当前对象不是 SmartArt。')
    const children = sheetSmartArtPresentationShapes(parent, command.shapeIds)
    if (!children.length || children.some(child => candidate.shapes?.some(shape => shape.id === child.id))) throw new RangeError('SmartArt 转换需要唯一的新形状身份。')
    const groupId = command.groupId ?? documentId('drawing-group'), point = documentShapePlaceholderIndex(candidate).get(parent.id)!
    const target = textTargets(candidate).find(target => (target.cellBlockId ?? target.blockId) === point.paragraph.id)!
    const state = candidate.drawingState ?? { version: 1 as const, revision: 0, groups: [], rootOrder: [...documentDrawingLeafOwners(candidate).values()].map(owner => owner.ref) }
    if (state.groups.some(group => group.id === groupId)) throw new RangeError('SmartArt 转换组合标识重复。')
    nextSelection = replaceText(candidate, { anchor: { ...target, offset: point.offset }, focus: { ...target, offset: point.offset + 1 } }, '')
    const converted: DocumentDrawingShapeDTO[] = []
    for (const child of [...children].reverse()) {
      nextSelection = replaceText(candidate, collapsedSelection({ ...target, offset: point.offset }), DOCUMENT_SHAPE_ATOM,
        { metadata: { shapeAtom: { version: 1, shapeId: child.id, runId: 'pending-shape-conversion' } } })
      const paragraph = findDocumentBlock(candidate, point.paragraph.id)!, run = paragraph.runs.find(run => run.text === DOCUMENT_SHAPE_ATOM
        && run.metadata?.shapeAtom && Reflect.get(run.metadata.shapeAtom, 'shapeId') === child.id)
      if (!run) throw new RangeError('SmartArt 子形状没有真实占位引用。')
      setDocumentShapeAtom(run, child.id)
      converted.unshift(normalizeDocumentShape({ ...child, placement: { ...parent.placement, anchor: { paragraphId: paragraph.id, runId: run.id } } }))
    }
    candidate.shapes = [...candidate.shapes!.filter(shape => shape.id !== parent.id), ...converted]
    const parentRef = 'shape:' + parent.id, container = [state.rootOrder, ...state.groups.map(group => group.members)].find(container => container.some(ref => drawingRefKey(ref) === parentRef))
    if (!container) throw new RangeError('SmartArt 转换缺少真实绘图层级位置。')
    container.splice(container.findIndex(ref => drawingRefKey(ref) === parentRef), 1, { kind: 'group', id: groupId })
    state.groups.push({ id: groupId, frame: parent.geometry, members: converted.map(child => ({ kind: 'shape', id: child.id })), ...(parent.placement.host ? { host: parent.placement.host } : {}) }); state.revision++
    candidate.drawingState = state
  } else if (command.id === 'doc.command.arrange-shapes') {
    if (!Array.isArray(command.shapeIds) || !command.shapeIds.length || command.shapeIds.length > 1000 || new Set(command.shapeIds).size !== command.shapeIds.length) throw new RangeError('形状排列选区无效。')
    for (const id of command.shapeIds) assertDocumentShapeEditable(candidate, id, context)
    const state = candidate.drawingState ?? { version: 1 as const, revision: 0, groups: [], rootOrder: [...documentDrawingLeafOwners(candidate).values()].map(owner => owner.ref) }
    const selected = command.shapeIds.map(id => 'shape:' + id), containers = [state.rootOrder, ...state.groups.map(group => group.members)]
    const container = containers.find(container => selected.every(key => container.some(ref => drawingRefKey(ref) === key)))
    if (!container) throw new RangeError('排列的形状必须属于同一绘图组合容器。')
    const refs = new Map(container.map(ref => [drawingRefKey(ref), ref]))
    const order = arrangeDocumentImageOrder([...refs.keys()], selected, command.zOrder ?? command.arrange)
    container.splice(0, container.length, ...order.map(key => refs.get(key)!)); state.revision++
    candidate.drawingState = state
  } else if (command.id === 'doc.command.remove-shapes') {
    if (!Array.isArray(command.shapeIds) || !command.shapeIds.length || command.shapeIds.length > 1000 || new Set(command.shapeIds).size !== command.shapeIds.length) throw new RangeError('形状删除选区无效。')
    for (const id of command.shapeIds) assertDocumentShapeEditable(candidate, id, context)
    // Re-resolve each stable atom after the previous deletion shifts offsets.
    for (const id of command.shapeIds) {
      const point = documentShapePlaceholderIndex(candidate).get(id)!, target = textTargets(candidate).find(target => (target.cellBlockId ?? target.blockId) === point.paragraph.id)!
      nextSelection = replaceText(candidate, { anchor: { ...target, offset: point.offset }, focus: { ...target, offset: point.offset + 1 } }, '')
    }
  } else {
    const original = assertDocumentShapeEditable(candidate, command.shapeId, context)
    let updated = original
    if (command.id === 'doc.command.update-shape-placement') {
      const placement = normalizeDocumentShapePlacement(command.placement)
      if (placement.anchor.paragraphId !== original.placement.anchor.paragraphId || placement.anchor.runId !== original.placement.anchor.runId
        || !sameDocumentBlockHost(placement.host, original.placement.host)) throw new RangeError('形状换锚点必须经过真实文字移动事务。')
      updated = { ...original, placement }
    } else if (command.id === 'doc.command.smart-art') {
      if (!original.shapeData?.smartArt) throw new RangeError('当前形状不是 SmartArt。')
      const theme = sheetSmartArtThemeFromShape(original)
      if (command.prepared && (command.prepared.authorSignature !== sheetSmartArtStableId('smart-art-author', JSON.stringify(original.shapeData.smartArt))
        || command.prepared.operationSignature !== sheetSmartArtStableId('smart-art-operations', JSON.stringify([command.operation])) || command.prepared.themeSignature !== (theme?.sourceSignature ?? ''))) throw new RangeError('SmartArt 计算作者、操作或主题已变化。')
      let data = command.prepared ? normalizeSheetShapeData({ version: 1, smartArt: command.prepared.data }).smartArt! : applySheetSmartArtOperation(original.shapeData.smartArt, command.operation, { userId: context.userId, theme })
      if (data.structureDirty) data = layoutSheetSmartArt(data, { ...data.viewport, userId: context.userId, theme })
      updated = { ...original, shapeData: { ...original.shapeData, smartArt: data } }
    } else {
      const patch = command.patch ?? {}, { clear, ...fields } = patch
      const graphics = normalizeShapeRenderInput({ ...original, ...fields,
        ...(command.shapeType ? { source: { kind: 'preset', preset: command.shapeType } } : {}),
        ...(command.shapeData === undefined ? {} : { shapeData: command.replaceShapeData ? command.shapeData : mergeSheetShapeData(original.shapeData, command.shapeData) }) })
      for (const key of clear ?? []) { if (!['name','description','metadata','shapeData'].includes(key)) throw new TypeError('形状清除字段无效。'); delete graphics[key] }
      const placement = command.placement ? normalizeDocumentShapePlacement(command.placement) : original.placement
      if (placement.anchor.paragraphId !== original.placement.anchor.paragraphId || placement.anchor.runId !== original.placement.anchor.runId
        || !sameDocumentBlockHost(placement.host, original.placement.host)) throw new RangeError('形状变换不能绕过真实文字事务更换锚点。')
      updated = normalizeDocumentShape({ ...graphics, placement })
    }
    candidate.shapes = candidate.shapes!.map(shape => shape.id === original.id ? updated : shape)
  }
  reconcileDocumentShapesAfterTextEdit(model, candidate)
  candidate.shapes = normalizeDocumentShapes(candidate.shapes, candidate)
  assertDocumentPermission(model.permissionRules ?? [], context, 'edit', [...permissionTargetsForChangedBlocks(model, candidate), ...documentShapeMutationPermissionTargets(model, candidate)])
  Object.assign(model, candidate)
  return nextSelection
}
