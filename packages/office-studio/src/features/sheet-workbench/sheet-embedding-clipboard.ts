import { SheetPasteModes } from '../../domain/sheet-clipboard-modes.ts'
import type { CellRange, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import type { SheetDrawingShapeDTO } from '../../domain/sheet-drawings.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { drawingAffineBounds, normalizeDrawingAffineGeometry } from '../../domain/drawing-affine.ts'
import { FEmbedHostSurface, type OfficeEmbedDescriptor } from '../../domain/office-embed.ts'
import { OFFICE_EMBEDDED_SHEET_DRAWING, readOfficeEmbeddedSheetDrawing } from '../../domain/office-embedded-anchor.ts'
import { GRID_HEADER_HEIGHT, GRID_HEADER_WIDTH } from '../../rendering/spreadsheet/layout.ts'
import { copyOfficeEmbedCarrier } from '../embedding/office-embed-copy.ts'
import { readOfficeEmbedResource, writeOfficeEmbedResource } from '../embedding/office-embed-model.ts'
import { normalizeSheetShape, SHEET_SHAPE_MAX_OBJECTS } from '../sheet-shapes/sheet-shape-model.ts'
import { sheetShapeDrawingGeometry, sheetShapeFrame, sheetShapeWithDrawingGeometry } from '../sheet-shapes/sheet-shape-placement.ts'
import { reconcileSheetDrawingState } from '../sheet-drawings/sheet-drawing-host.ts'
import { sheetClipboardBoundsContain, sheetClipboardObjectAxes, sheetClipboardObjectRange,
  sheetClipboardRangeBounds, type SheetClipboardObjectBounds } from './sheet-clipboard-object-geometry.ts'
import type { SheetClipboardLocation, SheetClipboardSnapshot } from './sheet-clipboard-types.ts'
import type { SheetClipboardTargetGeometry } from './sheet-clipboard-target.ts'
import { moveSheetClipboardFormulaReferences, type SheetClipboardMove } from './sheet-clipboard-references.ts'
import type { SheetPasteMode } from './sheet-paste.ts'
import { rewriteSheetShapeFormulaBindings } from './sheet-worksheet-references.ts'
import { readOfficeOleOccurrence, type OfficeOleFile } from '../../domain/office-ole-attachment'
import { assertOfficeOleCopyFiles, captureOfficeOleCopyFiles } from '../attachments/office-ole-copy'
import { mergeOfficeOleFiles } from '../attachments/office-ole-resource'

export interface SheetEmbeddingClipboardEntry {
  /** Captured world geometry keeps rotation, shear and reflection after source closure. */
  shape: SheetDrawingShapeDTO
  bounds: SheetClipboardObjectBounds
  descriptor?: OfficeEmbedDescriptor
  files?: Record<string, OfficeOleFile>
}
function boundsFor(shape: SheetDrawingShapeDTO): SheetClipboardObjectBounds {
  const bounds = drawingAffineBounds(shape.geometry)
  return { ...bounds, left: bounds.left + GRID_HEADER_WIDTH, top: bounds.top + GRID_HEADER_HEIGHT }
}
export function captureSheetClipboardEmbeddings(workbook: WorkbookModel, sheet: SpreadsheetSheet,
  range: CellRange, rows: readonly number[]): SheetEmbeddingClipboardEntry[] {
  const shapes = (sheet.shapes ?? []).filter(shape => shape.metadata?.[OFFICE_EMBEDDED_SHEET_DRAWING] !== undefined || readOfficeOleOccurrence(shape.metadata))
  if (!shapes.length) return []
  const bounds = sheetClipboardRangeBounds(workbook, sheet, range), axes = sheetClipboardObjectAxes(workbook, sheet)
  const rowSet = new Set(rows), resource = readOfficeEmbedResource(workbook)
  return shapes.flatMap(shape => {
    const frame = sheetShapeFrame(shape, axes)
    if (frame.width <= 0 || frame.height <= 0) return []
    const captured = sheetShapeWithDrawingGeometry(shape, sheetShapeDrawingGeometry(shape, axes), axes), footprint = boundsFor(captured)
    if (!sheetClipboardBoundsContain(bounds, footprint)) return []
    const cells = sheetClipboardObjectRange(workbook, sheet.id, footprint)
    for (let row = cells.startRow; row <= cells.endRow; row++) if (!rowSet.has(row)) return []
    const anchor = readOfficeEmbeddedSheetDrawing(captured.metadata)
    const ole = readOfficeOleOccurrence(captured.metadata)
    if (!anchor && !ole) throw new TypeError('所选区域的嵌入锚点无效。')
    const descriptor = anchor && resource.embeds[anchor.embeddingId]
    if (descriptor && (descriptor.hostAnchorId !== shape.id || descriptor.entry !== FEmbedHostSurface.SheetFloating
      || descriptor.lifecycle === 'soft-deleted')) throw new TypeError('嵌入关系与所选浮动对象不一致。')
    const storedDescriptor = descriptor ? cloneModel(descriptor) : undefined
    if (storedDescriptor) delete storedDescriptor.childUnitId
    return [{ shape: captured, bounds: footprint, ...(storedDescriptor ? { descriptor: storedDescriptor } : {}),
      ...(ole ? { files: captureOfficeOleCopyFiles(workbook, captured.metadata ?? {}) } : {}) }]
  })
}
export function assertSheetClipboardEmbeddings(snapshot: SheetClipboardSnapshot): void {
  if (snapshot.embeddings === undefined) return
  if (!Array.isArray(snapshot.embeddings) || snapshot.embeddings.length > SHEET_SHAPE_MAX_OBJECTS || !snapshot.source
    || snapshot.formulaOnly || snapshot.externalFormat || !snapshot.sourceOrigin || !snapshot.sourceBounds) {
    throw new TypeError('嵌入剪贴板缺少有效来源。')
  }
  const shapes = new Set<string>(), embeds = new Set<string>()
  for (const entry of snapshot.embeddings) {
    if (!entry || !entry.shape || !entry.bounds) throw new TypeError('嵌入剪贴板条目无效。')
    const shape = normalizeSheetShape(entry.shape, snapshot.source.sheetId), anchor = readOfficeEmbeddedSheetDrawing(shape.metadata)
    const ole = readOfficeOleOccurrence(shape.metadata)
    const bounds = boundsFor(shape)
    if ((!anchor && !ole) || shapes.has(shape.id) || anchor && (embeds.has(anchor.embeddingId)
      || anchor.parentUnitId !== undefined && anchor.parentUnitId !== snapshot.source.unitId)) throw new TypeError('嵌入剪贴板身份无效。')
    if (ole) assertOfficeOleCopyFiles(shape.metadata ?? {}, entry.files)
    else if (entry.files !== undefined) throw new TypeError('非附件对象不能携带附件文件。')
    if (snapshot.sourceOrigin.left !== snapshot.sourceBounds.left
      || snapshot.sourceOrigin.top !== snapshot.sourceBounds.top) throw new TypeError('嵌入剪贴板源几何无效。')
    if (!(['left', 'top', 'width', 'height'] as const).every(key => Number.isFinite(entry.bounds[key])
      && Math.abs(bounds[key] - entry.bounds[key]) <= Math.max(1e-6, Math.abs(bounds[key]) * 1e-12))
      || !sheetClipboardBoundsContain(snapshot.sourceBounds, bounds)) throw new TypeError('嵌入剪贴板几何与实际变换不一致。')
    const descriptor = entry.descriptor
    if (descriptor && (!anchor || descriptor.embedId !== anchor.embeddingId || descriptor.hostAnchorId !== shape.id
      || descriptor.hostUnitId !== snapshot.source.unitId || descriptor.hostType !== 2
      || descriptor.entry !== FEmbedHostSurface.SheetFloating || descriptor.lifecycle === 'soft-deleted')) {
      throw new TypeError('嵌入剪贴板关系与宿主不一致。')
    }
    if (descriptor && anchor) copyOfficeEmbedCarrier(anchor, { hostUnitId: snapshot.source.unitId, hostType: 2,
      hostAnchorId: shape.id, entry: FEmbedHostSurface.SheetFloating, descriptor, embedId: anchor.embeddingId })
    shapes.add(shape.id); if (anchor) embeds.add(anchor.embeddingId)
  }
}

/** Anchors and their resource descriptors share the range paste candidate and
 * history. A cut moves the original relationship; a copy creates a new one. */
export function pasteSheetClipboardEmbeddings(candidate: WorkbookModel, target: SheetClipboardLocation,
  snapshot: SheetClipboardSnapshot, geometry: SheetClipboardTargetGeometry, mode: SheetPasteMode, move?: SheetClipboardMove): void {
  if ((mode !== SheetPasteModes.All && mode !== SheetPasteModes.ExceptBorders) || snapshot.formulaOnly || snapshot.externalFormat
    || geometry.contentOnlyMerge || !snapshot.embeddings?.length) return
  assertSheetClipboardEmbeddings(snapshot)
  for (const entry of snapshot.embeddings!) if (entry.files) mergeOfficeOleFiles(candidate, entry.files)
  const destination = candidate.sheets.find(sheet => sheet.id === target.sheetId)!, source = move
    ? candidate.sheets.find(sheet => sheet.id === move.sourceSheetId)! : undefined
  const resource = readOfficeEmbedResource(candidate), moved = new Set(snapshot.embeddings.map(entry => entry.shape.id))
  const tiles = Math.ceil(geometry.rows.length / snapshot.rows.length) * Math.ceil(geometry.columns.length / snapshot.columns.length)
  const retained = (destination.shapes ?? []).filter(shape => source !== destination || !moved.has(shape.id)).length
  if (retained + tiles * snapshot.embeddings.length > SHEET_SHAPE_MAX_OBJECTS) throw new RangeError('粘贴后的形状数量超过预算。')
  // Bound expansion before copying potentially large child snapshots per tile.
  // This is an allocation safety limit, not a measured performance threshold.
  if (tiles * new TextEncoder().encode(JSON.stringify(snapshot.embeddings)).byteLength > 64 * 1024 * 1024) {
    throw new RangeError('平铺后的嵌入剪贴板超过 64 MiB 内存预算。')
  }
  if (source) source.shapes = (source.shapes ?? []).filter(shape => !moved.has(shape.id))
  destination.shapes ??= []
  const ids = new Set(destination.shapes.map(shape => shape.id)), origin = snapshot.sourceOrigin!
  let resourcesChanged = false
  for (let row = 0; row < geometry.rows.length; row += snapshot.rows.length) {
    for (let col = 0; col < geometry.columns.length; col += snapshot.columns.length) {
      const tile = { startRow: geometry.rows[row]!, endRow: geometry.rows[Math.min(geometry.rows.length - 1, row + snapshot.rows.length - 1)]!,
        startCol: geometry.columns[col]!, endCol: geometry.columns[Math.min(geometry.columns.length - 1, col + snapshot.columns.length - 1)]! }
      const targetBounds = sheetClipboardRangeBounds(candidate, destination, tile)
      for (const entry of snapshot.embeddings) {
        const id = move ? entry.shape.id : crypto.randomUUID()
        if (ids.has(id)) throw new TypeError('粘贴后的嵌入对象 ID 已存在。')
        const transform = normalizeDrawingAffineGeometry(entry.shape.geometry)
        transform.matrix.e += targetBounds.left - origin.left; transform.matrix.f += targetBounds.top - origin.top
        const shape = sheetShapeWithDrawingGeometry({ ...cloneModel(entry.shape), id, sheetId: destination.id },
          transform, sheetClipboardObjectAxes(candidate, destination))
        if (move) rewriteSheetShapeFormulaBindings(shape.shapeData,
          formula => moveSheetClipboardFormulaReferences(formula, move.sourceSheetName, move.targetSheetName, move))
        const anchor = readOfficeEmbeddedSheetDrawing(shape.metadata)
        if (!move && anchor) {
          const copied = copyOfficeEmbedCarrier(anchor, { hostUnitId: candidate.id!, hostType: 2, hostAnchorId: id,
            entry: FEmbedHostSurface.SheetFloating, descriptor: entry.descriptor })
          shape.metadata = { ...shape.metadata, [OFFICE_EMBEDDED_SHEET_DRAWING]: copied.anchor }
          if (copied.descriptor) {
            if (resource.embeds[copied.descriptor.embedId]) throw new TypeError('粘贴后的嵌入关系 ID 已存在。')
            resource.embeds[copied.descriptor.embedId] = copied.descriptor; resourcesChanged = true
          }
        }
        // The embedded workbench host follows its new worksheet; author policy remains unchanged.
        const context = shape.metadata?.officeEmbedHostContext
        if (context && typeof context === 'object' && !Array.isArray(context)) shape.metadata!.officeEmbedHostContext = { ...context, unitId: candidate.id!, subUnitId: destination.id }
        const presentation = shape.metadata?.nativePresentationImage
        if (presentation && typeof presentation === 'object' && !Array.isArray(presentation)) (shape.metadata ??= {}).nativePresentationImage = { ...presentation, id }
        ids.add(id); destination.shapes.push(shape)
        const footprint = sheetClipboardObjectRange(candidate, destination.id, boundsFor(shape))
        if (destination.rowCount !== undefined) destination.rowCount = Math.max(destination.rowCount, footprint.endRow + 1)
        if (destination.columnCount !== undefined) destination.columnCount = Math.max(destination.columnCount, footprint.endCol + 1)
      }
      if (destination.shapes.length > SHEET_SHAPE_MAX_OBJECTS) throw new RangeError('粘贴后的形状数量超过预算。')
    }
  }
  if (resourcesChanged) writeOfficeEmbedResource(candidate, resource)
  if (source && source.id !== destination.id && source.drawingState) {
    const refs = [...source.drawingState.rootOrder, ...source.drawingState.groups.flatMap(group => group.members)]
    // Other resource hooks have already moved their leaves in this same candidate.
    // Reconcile their explicit IDs together, preserving every remaining group.
    const images = new Set(snapshot.images?.map(entry => entry.image.id)), charts = new Set(snapshot.workbookResources?.charts?.map(chart => chart.id)),
      slicers = new Set(snapshot.workbookResources?.slicers?.map(slicer => slicer.id))
    reconcileSheetDrawingState(candidate, source.id, { removedRefs: refs.filter(ref => ref.kind === 'shape' && moved.has(ref.id)
      || ref.kind === 'image' && images.has(ref.id) || ref.kind === 'chart' && charts.has(ref.id)
      || (ref.kind === 'slicer' || ref.kind === 'timeline') && slicers.has(ref.id)) })
  }
  reconcileSheetDrawingState(candidate, destination.id)
}
