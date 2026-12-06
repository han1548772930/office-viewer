import type { OfficeStudio } from './office-studio.ts'
import type { DocumentModel } from '../domain/model.ts'
import { FShape as SharedShape, FConnectorShape as SharedConnector, type ShapeHandleHost, type SheetShapePublicCreateInput } from './shapes.ts'
import { normalizeSheetShape, assertSheetShapeJson, SheetShapeError } from '../features/sheet-shapes/sheet-shape-model.ts'
import { canViewProtectedRanges } from '../features/sheet-protection/range-protection.ts'
import { sheetDrawingRefAffectedRanges } from '../features/sheet-drawings/sheet-drawing-host.ts'
import { sheetClipboardObjectAxes } from '../features/sheet-workbench/sheet-clipboard-object-geometry.ts'
import { sheetShapeDrawingGeometry, sheetShapePlacementFromGeometry } from '../features/sheet-shapes/sheet-shape-placement.ts'
import { sheetShapePlacementFromPublic, sheetShapePlacementToPublic, type SheetShapePublicPlacementInput } from '../features/sheet-shapes/sheet-shape-public-placement.ts'
import { sheetShapeDataFromPublic } from '../features/sheet-shapes/sheet-shape-public-input.ts'
import type { SheetShapePublicRecord } from '../features/sheet-shapes/sheet-shape-public.ts'
import { SHEET_SHAPE_COMMANDS } from './sheet-shape-commands.ts'
import { SHEET_DRAWING_GROUP_COMMAND_IDS } from '../features/drawing-groups/index.ts'
import { documentFromPublicInput } from './document-input.ts'
import { createBlankDocument } from '../domain/model.ts'
import { getSheetShapeEditorOwner } from './sheet-shape-editors.ts'
export { FShape, FShapeText, FShapeRichTextValue } from './shapes.ts'
export type { ShapeHandleHost, ShapeHandlePatch, SheetShapeTransform, SheetShapePublicCreateInput, SheetShapePublicUpdateInput, SheetShapeSvgOptions } from './shapes.ts'

const copy = <T>(value: T): T => JSON.parse(JSON.stringify(value)) as T
const decodeDocument = (snapshot: SheetShapePublicRecord): DocumentModel => documentFromPublicInput(snapshot, createBlankDocument())
const inputOptions = { decodeDocument }

function readShape(api: OfficeStudio, unitId: string, sheetId: string, shapeId: string) {
  if (api.isDisposed) return null
  const workbook = api.getWorkbookModel(unitId), sheet = workbook?.sheets.find(sheet => sheet.id === sheetId), shape = sheet?.shapes?.find(shape => shape.id === shapeId)
  if (!workbook || !sheet || !shape) return null
  api.assertCanViewWorksheet(unitId, sheetId)
  if (!canViewProtectedRanges(sheet, sheetDrawingRefAffectedRanges(workbook, sheetId, [{ kind: 'shape', id: shapeId }]), api.currentUserId)) throw new SheetShapeError('SHEET_SHAPE_PERMISSION', '没有查看形状完整范围的权限。')
  return { workbook, sheet, shape: normalizeSheetShape(shape, sheetId) }
}

export function createSheetShapeHandleHost(api: OfficeStudio, unitId: string, sheetId: string): ShapeHandleHost {
  const captures = new WeakSet<() => void>()
  return { hostType: 2, unitId, subUnitId: sheetId, userId: () => api.currentUserId,
    smartArtWorkerFactory: () => api.createAuxiliaryWorker('smartArt', unitId),
    capture() {
      const workbook = api.getWorkbookModel(unitId), sheet = workbook?.sheets.find(value => value.id === sheetId)
      if (api.isDisposed || !workbook || !sheet) throw new SheetShapeError('SHEET_SHAPE_STALE', '形状所在工作表已关闭。')
      const revision = api.getWorkbookRevision(unitId), history = api.editor.history.units[unitId], savepoint = api.editor.history.captureSavepoint(unitId)
      const user = api.currentUserId, active = api.activeWorkbookId, kind = api.editor.state.activeKind, activeSheet = workbook.activeSheetId
      const editor = getSheetShapeEditorOwner(api, unitId)
      const assertCurrent = () => {
        const current = api.getWorkbookModel(unitId), latest = api.editor.history.captureSavepoint(unitId)
        if (api.isDisposed || current !== workbook || current.sheets.find(value => value.id === sheetId) !== sheet
          || api.getWorkbookRevision(unitId) !== revision || api.editor.history.units[unitId] !== history
          || latest.generation !== savepoint.generation || latest.revision !== savepoint.revision
          || api.currentUserId !== user || api.activeWorkbookId !== active || api.editor.state.activeKind !== kind
          || current.activeSheetId !== activeSheet || getSheetShapeEditorOwner(api, unitId) !== editor) {
          throw new SheetShapeError('SHEET_SHAPE_STALE', '准备图片期间形状内容、工作表或历史已改变，请重新操作。')
        }
      }
      captures.add(assertCurrent)
      return assertCurrent
    },
    assertCurrent(token) {
      if (typeof token !== 'function' || !captures.has(token as () => void)) throw new SheetShapeError('SHEET_SHAPE_STALE', '形状准备凭据无效。')
      ;(token as () => void)()
    },
    read(id) { const state = readShape(api, unitId, sheetId, id); return state ? { ...state.shape, geometry: sheetShapeDrawingGeometry(state.shape, sheetClipboardObjectAxes(state.workbook, state.sheet)) } : null },
    list() { return getWorksheetShapes(api, unitId, sheetId).map(handle => this.read(handle.getId())).filter((shape): shape is NonNullable<typeof shape> => shape !== null) },
    patch(id, patch) { return api.executeCommandSync(SHEET_SHAPE_COMMANDS.update, { unitId, sheetId, shapeId: id, patch }) === true },
    remove(id) { return api.executeCommandSync(SHEET_DRAWING_GROUP_COMMAND_IDS.remove, { unitId, sheetId, selection: [{ kind: 'shape', id }] }) === true },
    arrange(id, arrangeType, zOrder) { return api.executeCommandSync(SHEET_DRAWING_GROUP_COMMAND_IDS.arrange, { unitId, sheetId, selection: [{ kind: 'shape', id }], ...(zOrder === undefined ? { arrangeType } : { zOrder }) }) === true },
    convertSmartArt(id, conversionIds) { return api.executeCommandSync(SHEET_SHAPE_COMMANDS.convertSmartArt, { unitId, sheetId, shapeId: id, conversionIds }) === true },
    handle(id) { return getWorksheetShape(api, unitId, sheetId, id) },
  }
}
function sheetPlacement(api: OfficeStudio, unitId: string, sheetId: string, id: string) {
  const state = readShape(api, unitId, sheetId, id)
  return state ? sheetShapePlacementToPublic(state.shape.placement ?? sheetShapePlacementFromGeometry(state.shape.geometry, 'position', sheetClipboardObjectAxes(state.workbook, state.sheet))) : null
}
function setSheetPlacement(api: OfficeStudio, unitId: string, sheetId: string, id: string, input: SheetShapePublicPlacementInput): boolean {
  const state = readShape(api, unitId, sheetId, id)
  if (!state) return false
  const placement = sheetShapePlacementFromPublic(input, sheetClipboardObjectAxes(state.workbook, state.sheet))
  return api.executeCommandSync(SHEET_SHAPE_COMMANDS.update, { unitId, sheetId, shapeId: id, patch: { placement } }) === true
}
export class FSheetShape extends SharedShape {
  private readonly api: OfficeStudio;
  constructor(api: OfficeStudio, unitId: string, sheetId: string, id: string) { super(createSheetShapeHandleHost(api, unitId, sheetId), id)
    this.api = api;
     }
  getPlacement() { return sheetPlacement(this.api, this.unitId, this.subUnitId, this.shapeId) }
  setPlacement(input: SheetShapePublicPlacementInput): boolean { return setSheetPlacement(this.api, this.unitId, this.subUnitId, this.shapeId, input) }
  setPosition(row: number, column: number, rowOffset: number, columnOffset: number): this { const current = this.getTransform(); if (current) this.setPlacement({ kind: 'position', from: { row, column, rowOffset, columnOffset }, width: current.width, height: current.height }); return this }
}
export class FConnectorShape extends SharedConnector {
  private readonly api: OfficeStudio;
  constructor(api: OfficeStudio, unitId: string, sheetId: string, id: string) { super(createSheetShapeHandleHost(api, unitId, sheetId), id)
    this.api = api;
     }
  getPlacement() { return sheetPlacement(this.api, this.unitId, this.subUnitId, this.shapeId) }
  setPlacement(input: SheetShapePublicPlacementInput): boolean { return setSheetPlacement(this.api, this.unitId, this.subUnitId, this.shapeId, input) }
  setPosition(row: number, column: number, rowOffset: number, columnOffset: number): this { const current = this.getTransform(); if (current) this.setPlacement({ kind: 'position', from: { row, column, rowOffset, columnOffset }, width: current.width, height: current.height }); return this }
}

export function getWorksheetShape(api: OfficeStudio, unitId: string, sheetId: string, shapeId: string): FSheetShape | FConnectorShape | null { const state = readShape(api, unitId, sheetId, shapeId); return !state ? null : state.shape.shapeData?.connector || state.shape.source.kind === 'preset' && /Connector/.test(state.shape.source.preset) ? new FConnectorShape(api, unitId, sheetId, shapeId) : new FSheetShape(api, unitId, sheetId, shapeId) }
export function getWorksheetShapes(api: OfficeStudio, unitId: string, sheetId: string): Array<FSheetShape | FConnectorShape> { const workbook = api.getWorkbookModel(unitId), sheet = workbook?.sheets.find(sheet => sheet.id === sheetId); api.assertCanViewWorksheet(unitId, sheetId); return (sheet?.shapes ?? []).map(shape => getWorksheetShape(api, unitId, sheetId, shape.id)).filter((value): value is FSheetShape | FConnectorShape => value !== null) }
export function insertWorksheetShape(api: OfficeStudio, unitId: string, sheetId: string, input: SheetShapePublicCreateInput): FSheetShape | FConnectorShape | null {
  assertSheetShapeJson(input); const id = crypto.randomUUID(), frame = input.transform ?? {}, shapeData = input.shapeData ? sheetShapeDataFromPublic({ ...input.shapeData, shapeType: input.shapeType }, inputOptions) : undefined,
    changed = api.executeCommandSync(SHEET_SHAPE_COMMANDS.insert, { unitId, sheetId, create: copy({ id, preset: input.shapeType, left: frame.left, top: frame.top, width: frame.width, height: frame.height, rotation: frame.rotation, flipX: frame.flipX, flipY: frame.flipY, name: input.name, description: input.description, visible: input.visible, selectable: input.selectable, shapeData }) }) === true
  if (!changed) return null
  return getWorksheetShape(api, unitId, sheetId, id)
}
