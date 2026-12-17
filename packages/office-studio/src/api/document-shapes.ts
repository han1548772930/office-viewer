import { DocDrawingKind, DocWrapStyle } from '../domain/document-kinds'
import type { FDocument } from './facade'
import { createBlankDocument } from '../domain/model'
import type { DocumentDrawingHost, DocumentDrawingShapeDTO, DocumentShapeCreateInput, DocumentShapePlacement } from '../domain/document-shapes'
import type { ShapeRenderInput } from '../domain/sheet-shapes'
import { cloneModel } from '../domain/serialization'
import { multiplyDrawingAffine } from '../domain/drawing-affine'
import { FShape, FConnectorShape, type ShapeHandleHost, type ShapeHandlePatch } from './shapes'
import { documentTableApiScope, documentTableApiSelection } from './document-table-scope'
import { documentSegmentIdForHost } from './document-segments'
import { normalizeDocumentShapePlacement } from '../features/document/shapes/document-shape-model'
import { documentShapePermissionTargets } from '../features/document/shapes/document-shape-permissions'
import { assertDocumentPermission } from '../features/document/permissions/document-permissions'
import { sameDocumentBlockHost } from '../features/document/model/document-block-host'
import { assertDocumentShapeRequestData } from './document-shape-command-host'
import { sheetShapeDataFromPublic } from '../features/sheet-shapes/sheet-shape-public-input'
import { documentFromPublicInput } from './document-input'
import { drawingDescendants, indexDrawingState, readDrawingState } from '../features/drawing-groups/drawing-group-model'
import {readBorrowedDocumentDrawingLayout} from './document-image-layout'
import {documentLayoutShapes} from '../features/document/layout/document-shape-layout'
import {documentShapeGestureCommand,captureDocumentShapeCanvasTarget} from '../features/document/controllers/document-shape-canvas'
function liveProjection(document:FDocument,shape:DocumentDrawingShapeDTO){const layout=readBorrowedDocumentDrawingLayout(document.getModel(),shape.placement.host);return layout&&documentLayoutShapes(layout).find(item=>item.shape.id===shape.id)}

export interface DocumentShapePublicCreateInput extends Omit<DocumentShapeCreateInput, 'shapeData'> { shapeData?: Record<string, unknown> }
export { assertDocumentShapeRequestData } from './document-shape-command-host'
function requiredShape(document: FDocument, shapeId: string): DocumentDrawingShapeDTO | undefined {
  const shape = document.getModel().shapes?.find(shape => shape.id === shapeId)
  if (!shape) return undefined
  assertDocumentPermission(document.getModel().permissionRules ?? [], { documentId: document.id, userId: document.getCurrentUserId() }, 'view', documentShapePermissionTargets(document.getModel(), shapeId))
  return shape
}
function positionOffsets(shape: DocumentDrawingShapeDTO): { x: number; y: number } {
  return { x: shape.placement.wrappingStyle === DocWrapStyle.Inline ? 0 : shape.placement.positionH?.posOffset ?? 0,
    y: shape.placement.wrappingStyle === DocWrapStyle.Inline ? 0 : shape.placement.positionV?.posOffset ?? 0 }
}
function graphics(shape: DocumentDrawingShapeDTO,document:FDocument): ShapeRenderInput {
  const { placement: _placement, ...core } = shape, origin = positionOffsets(shape)
  return cloneModel({ ...core, geometry:liveProjection(document,shape)?.geometry?? { ...core.geometry, matrix: multiplyDrawingAffine({ a: 1, b: 0, c: 0, d: 1, e: origin.x, f: origin.y }, core.geometry.matrix) } })
}
function execute(document: FDocument, shape: DocumentDrawingShapeDTO, command: Parameters<FDocument['executeCommand']>[0]): boolean {
  const segmentId = shape.placement.host ? documentSegmentIdForHost(document.getModel(), shape.placement.host) : '', scope = documentTableApiScope(document, segmentId)
  return document.executeCommand({ ...command, ...(scope.host ? { host: { ...scope.host } } : {}) }, documentTableApiSelection(document, scope)).changed
}

export function createDocumentShapeHandleHost(document: FDocument, owner?: DocumentDrawingHost): ShapeHandleHost {
  const host: ShapeHandleHost = {
    smartArtWorkerFactory: () => document.createAuxiliaryWorker('smartArt'),
    hostType: 1, unitId: document.id, subUnitId: document.id, userId: () => document.getCurrentUserId(),
    capture(){const ownerToken=document.captureDrawingOwner();return {owner:ownerToken,host:cloneModel(owner)}} ,
    assertCurrent(token){if(!token||typeof token!=='object'||typeof Reflect.get(token,'owner')?.assertCurrent!=='function'
      ||!sameDocumentBlockHost(Reflect.get(token,'host'),owner))throw new RangeError('文档形状异步目标已变化。');Reflect.get(token,'owner').assertCurrent()},
    read(id) { const shape = requiredShape(document, id); return shape && sameDocumentBlockHost(shape.placement.host, owner) ? graphics(shape,document) : null },
    list() { return (document.getModel().shapes ?? []).filter(shape => sameDocumentBlockHost(shape.placement.host, owner)).map(shape => { requiredShape(document, shape.id); return graphics(shape,document) }) },
    patch(id, patch: ShapeHandlePatch) {
      assertDocumentShapeRequestData(patch)
      const shape = requiredShape(document, id)
      if (!shape || !sameDocumentBlockHost(shape.placement.host, owner)) return false
      const projection=patch.geometry&&liveProjection(document,shape)
      if(projection&&patch.geometry){const segment=shape.placement.host?documentSegmentIdForHost(document.getModel(),shape.placement.host):'',scope=documentTableApiScope(document,segment),selection=documentTableApiSelection(document,scope),command=documentShapeGestureCommand({target:captureDocumentShapeCanvasTarget(document.getModel(),id,selection,shape.placement.host),shape:projection,start:{x:0,y:0},pointerId:-1},patch.geometry)
        if(command.id==='doc.command.update-shape-data')return execute(document,shape,{...command,patch:{...patch,...command.patch}})}
      const origin = positionOffsets(shape), local = patch.geometry && { ...patch.geometry,
        matrix: multiplyDrawingAffine({ a: 1, b: 0, c: 0, d: 1, e: -origin.x, f: -origin.y }, patch.geometry.matrix) }
      const clean = JSON.parse(JSON.stringify({ ...patch, ...(local ? { geometry: local } : {}) })) as ShapeHandlePatch
      return execute(document, shape, { id: 'doc.command.update-shape-data', shapeId: id, patch: clean })
    },
    remove(id) { const shape = requiredShape(document, id); return !!shape && execute(document, shape, { id: 'doc.command.remove-shapes', shapeIds: [id] }) },
    arrange(id, arrange, zOrder) { const shape = requiredShape(document, id); return !!shape && execute(document, shape,
      { id: 'doc.command.arrange-shapes', shapeIds: [id], arrange, ...(zOrder === undefined ? {} : { zOrder }) }) },
    convertSmartArt(id, ids) { const shape = requiredShape(document, id); return !!shape && execute(document, shape,
      { id: 'doc.command.convert-smart-art', shapeId: id, shapeIds: [...ids] }) },
    handle(id) { return getDocumentShape(document, id) },
  }
  return host
}
export class FDocumentShape extends FShape {
  private readonly document: FDocument;
  constructor(document: FDocument, id: string, owner?: DocumentDrawingHost) { super(createDocumentShapeHandleHost(document, owner), id)
    this.document = document;
     }
  getPlacement(): DocumentShapePlacement | null { const shape = requiredShape(this.document, this.getId()); return shape ? cloneModel(shape.placement) : null }
  setPlacement(placement: DocumentShapePlacement): this {
    assertDocumentShapeRequestData(placement)
    const shape = requiredShape(this.document, this.getId()); if (shape) execute(this.document, shape, { id: 'doc.command.update-shape-placement', shapeId: shape.id, placement: normalizeDocumentShapePlacement(JSON.parse(JSON.stringify(placement))) })
    return this
  }
}
export class FDocumentConnectorShape extends FConnectorShape {
  private readonly document: FDocument;
  constructor(document: FDocument, id: string, owner?: DocumentDrawingHost) { super(createDocumentShapeHandleHost(document, owner), id)
    this.document = document;
     }
  getPlacement(): DocumentShapePlacement | null { const shape = requiredShape(this.document, this.getId()); return shape ? cloneModel(shape.placement) : null }
}
export function getDocumentShape(document: FDocument, shapeId: string): FDocumentShape | FDocumentConnectorShape | null {
  const shape = requiredShape(document, shapeId)
  if (!shape) return null
  return shape.shapeData?.connector || shape.source.kind === 'preset' && /Connector/.test(shape.source.preset)
    ? new FDocumentConnectorShape(document, shapeId, shape.placement.host) : new FDocumentShape(document, shapeId, shape.placement.host)
}
export function getDocumentShapes(document: FDocument): Array<FDocumentShape | FDocumentConnectorShape> {
  const model = document.getModel(), state = model.drawingState && readDrawingState(model.drawingState)
  const order = state ? drawingDescendants(indexDrawingState(state), state.rootOrder).filter(ref => ref.kind === DocDrawingKind.Shape).map(ref => ref.id) : (model.shapes ?? []).map(shape => shape.id)
  return order.map(id => getDocumentShape(document, id)).filter((shape): shape is FDocumentShape | FDocumentConnectorShape => !!shape)
}
export function insertDocumentShape(document: FDocument, input: DocumentShapePublicCreateInput): FDocumentShape | FDocumentConnectorShape | null {
  assertDocumentShapeRequestData(input)
  const segmentId = input.placement.anchor.segmentId ?? '', scope = documentTableApiScope(document, segmentId), shapeId = input.id ?? `shape-${crypto.randomUUID()}`
  const { id: _id, shapeData, ...options } = input
  const normalized = shapeData === undefined ? undefined : sheetShapeDataFromPublic(shapeData, { decodeDocument: snapshot => documentFromPublicInput(snapshot, createBlankDocument()) })
  const command = JSON.parse(JSON.stringify({ ...options, ...(normalized ? { shapeData: normalized } : {}), shapeId, id: 'doc.command.insert-shape', ...(scope.host ? { host: scope.host } : {}) }))
  const result = document.executeCommand(command, documentTableApiSelection(document, scope))
  return result.changed ? getDocumentShape(document, shapeId) : null
}
