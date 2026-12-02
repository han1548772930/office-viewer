import type { DocumentBlock, InlineRun, SpreadsheetSheet, WorkbookModel } from '../../domain/model'
import type { SheetDrawingShapeDTO } from '../../domain/sheet-drawings'
import { drawingAffineFromFrame, normalizeDrawingAffineGeometry } from '../../domain/drawing-affine'
import { cloneModel } from '../../domain/serialization'
import { OFFICE_OLE_DRAWING, OfficeOleError, oleRecord, readOfficeOleOccurrence, type OfficeOleResource } from '../../domain/office-ole-attachment'
import { documentStoredBlockHosts } from '../document/model/document-block-host'
import { visitDocumentBlocks } from '../document/model/document-structural-blocks'
import { documentImageAtom, setDocumentImageAtom } from '../document/images/document-image-atom'
import { documentImageFromDrawing } from '../../api/document-image-body'
import { normalizeDocumentImage } from '../document/images/document-image-model'
import { normalizeSheetShape } from '../sheet-shapes/sheet-shape-model'
import { sheetShapePlacementFromGeometry } from '../sheet-shapes/sheet-shape-placement'
import { sheetClipboardObjectAxes } from '../sheet-workbench/sheet-clipboard-object-geometry'
import { reconcileSheetDrawingState } from '../sheet-drawings/sheet-drawing-host'
import { officeOleCarriers, type OfficeOleCarrier } from './office-ole-carriers'
import { OFFICE_OLE_DRAWING_TYPE, officeOleNativeExtent } from './office-ole-opc'
import type { OfficeOlePublicObject } from './office-ole-native'
import type { OfficeOleHostModel } from './office-ole-resource'

const carrierSvg = 'data:image/svg+xml;base64,' + btoa('<svg xmlns="http://www.w3.org/2000/svg" width="1" height="1"/>')
function occurrence(object: OfficeOlePublicObject, drawing: Record<string, unknown>, resource: OfficeOleResource) {
  const id = object.fileId ?? drawing.oleAttachmentId
  if (id !== undefined && id !== null && (typeof id !== 'string' || !resource.files[id]))
    throw new OfficeOleError('OLE_MISSING_BYTES', '附件绘图引用了不存在的原文件。')
  const metadata = { [OFFICE_OLE_DRAWING]: { version: 1, status: object.status === 'missing' ? 'opaque' : object.status,
    ...(id ? { attachmentId: id } : {}), ...((object.fileName ?? drawing.oleFileName) !== undefined ? { fileName: object.fileName ?? drawing.oleFileName } : {}),
    ...(drawing.oleOnlineUnit !== undefined ? { onlineUnit: drawing.oleOnlineUnit } : {}) } }
  const normalized = readOfficeOleOccurrence(metadata)!
  return { [OFFICE_OLE_DRAWING]: normalized }
}
function sheetDrawing(workbook: WorkbookModel, sheet: SpreadsheetSheet, object: OfficeOlePublicObject): Record<string, unknown> {
  const resources = workbook.metadata?.sheetImagePublicResources
  if (!Array.isArray(resources)) return {}
  for (const value of resources) {
    const entry = oleRecord(value)
    if (entry?.name !== 'SHEET_DRAWING_PLUGIN' || typeof entry.data !== 'string') continue
    const units = oleRecord(JSON.parse(entry.data)), drawings = oleRecord(oleRecord(units?.[sheet.id])?.data)
    const drawing = oleRecord(drawings?.[object.drawingId] ?? drawings?.[object.id])
    if (drawing) return drawing
  }
  return {}
}
function createSheetCarrier(model: WorkbookModel, object: OfficeOlePublicObject, resource: OfficeOleResource): Record<string, unknown> {
  const sheet = model.sheets.find(sheet => sheet.id === object.subUnitId)
  if (!sheet) throw new OfficeOleError('OLE_CARRIER_MISSING', '附件公开资源缺少所属工作表。')
  const drawing = sheetDrawing(model, sheet, object)
  if (drawing.drawingType !== undefined && drawing.drawingType !== OFFICE_OLE_DRAWING_TYPE)
    throw new OfficeOleError('OLE_CARRIER_CONFLICT', '附件公开资源与已有绘图类型冲突。')
  const initial = oleRecord(object.initialGeometry)
  const transform = initial?.matrix ? initial : oleRecord(drawing.transform) ?? initial
  const geometry = transform?.matrix ? normalizeDrawingAffineGeometry(transform)
    : transform && typeof transform.width === 'number' && typeof transform.height === 'number'
      && typeof transform.left === 'number' && typeof transform.top === 'number'
      ? drawingAffineFromFrame({ left: transform.left, top: transform.top, width: transform.width, height: transform.height },
        typeof transform.angle === 'number' ? transform.angle : 0) : undefined
  if (!geometry) throw new OfficeOleError('OLE_CARRIER_MISSING', '附件公开资源缺少可恢复的实际绘图几何。')
  if (transform?.flipX === true) { geometry.matrix.e += geometry.matrix.a * geometry.width; geometry.matrix.f += geometry.matrix.b * geometry.width; geometry.matrix.a *= -1; geometry.matrix.b *= -1 }
  if (transform?.flipY === true) { geometry.matrix.e += geometry.matrix.c * geometry.height; geometry.matrix.f += geometry.matrix.d * geometry.height; geometry.matrix.c *= -1; geometry.matrix.d *= -1 }
  const kind = drawing.anchorType === '1' ? 'both' : drawing.anchorType === '0' ? 'position' : 'none'
  const shape: SheetDrawingShapeDTO = normalizeSheetShape({ id: object.drawingId || object.id, sheetId: sheet.id,
    geometry, placement: sheetShapePlacementFromGeometry(geometry, kind, sheetClipboardObjectAxes(model, sheet)), source: { kind: 'preset', preset: 'rect' },
    name: object.fileName ?? object.progId, visible: drawing.hidden !== true, selectable: drawing.selectable !== false,
    metadata: { ...occurrence(object, drawing, resource), publicOleDrawing: cloneModel(drawing) } }, sheet.id)
  if ((sheet.images ?? []).some(image => image.id === shape.id) || (sheet.shapes ?? []).some(existing => existing.id === shape.id))
    throw new OfficeOleError('OLE_CARRIER_CONFLICT', '附件公开资源的绘图标识与现有对象冲突。')
  ;(sheet.shapes ??= []).push(shape)
  reconcileSheetDrawingState(model, sheet.id)
  return shape.metadata!
}

/** Recover a fixed public drawing on its existing logical anchor. Inconsistent
 * resources fail atomically instead of silently dropping unattached objects. */
export function ensureOfficeOlePublicCarrier(model: OfficeOleHostModel, object: OfficeOlePublicObject, resource: OfficeOleResource): OfficeOleCarrier {
  let metadata: Record<string, unknown> | undefined
  if (model.kind === 'workbook') {
    const shape = model.sheets.find(sheet => sheet.id === object.subUnitId)?.shapes?.find(shape => shape.id === object.drawingId || shape.id === object.id)
    if (shape) {
      metadata = shape.metadata ??= {}
      Object.assign(metadata, occurrence(object, oleRecord(metadata.publicOleDrawing) ?? {}, resource))
    } else metadata = createSheetCarrier(model, object, resource)
  } else {
    const matches: Array<{ block: DocumentBlock; run: InlineRun }> = []
    for (const { blocks } of [{ blocks: model.blocks }, ...documentStoredBlockHosts(model)]) visitDocumentBlocks(blocks, block => {
      for (const run of block.runs) if (run.text === '\uFFFC' && (run.id === object.id || documentImageAtom(run)?.imageId === object.drawingId
        || oleRecord(run.metadata?.univerBodyCustomBlock)?.blockId === object.drawingId
        || oleRecord(run.metadata?.univerBodyDrawingSource)?.drawingId === object.drawingId)) matches.push({ block, run })
    })
    if (matches.length !== 1) throw new OfficeOleError('OLE_CARRIER_MISSING', '附件公开资源缺少唯一的文档内容锚点。')
    const run = matches[0]!.run, drawing = oleRecord(run.metadata?.univerBodyDrawingSource) ?? {}
    metadata = run.metadata ??= {}
    if (!documentImageAtom(run)) {
      const dimensions = oleRecord(oleRecord(drawing.docTransform)?.size) ?? oleRecord(drawing.transform)
        ?? oleRecord(object.initialGeometry) ?? officeOleNativeExtent(object.xml)
      if (!dimensions || typeof dimensions.width !== 'number' || typeof dimensions.height !== 'number')
        throw new OfficeOleError('OLE_CARRIER_MISSING', '附件公开资源缺少可恢复的文档绘图尺寸。')
      // The image atom supplies the common geometry/selection contract. OLE
      // rendering paints its actual file glyph and caption and loads no bitmap.
      const image = normalizeDocumentImage(documentImageFromDrawing(drawing, carrierSvg, dimensions.width, dimensions.height, 0))
      setDocumentImageAtom(run, object.drawingId || run.id, image)
      metadata = run.metadata!
    }
    Object.assign(metadata, occurrence(object, drawing, resource))
  }
  const carrier = officeOleCarriers(model).find(carrier => carrier.metadata === metadata)
  if (!carrier) throw new OfficeOleError('OLE_CARRIER_MISSING', '附件公开资源无法恢复实际绘图宿主。')
  return carrier
}
