import type { CellRange, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import { SheetDrawingAnchorTypes, type SheetImageAnchor } from '../../domain/sheet-images.ts'
import { SheetShapePlacementKinds, type SheetShapeMarker } from '../../domain/sheet-shapes.ts'
import { sheetImageAxisSwapped, sheetImageProjectAnchor, sheetImagePublicMarker } from '../sheet-images/sheet-image-placement.ts'
import { reprojectSheetImageAffine } from '../sheet-images/sheet-image-structure.ts'
import { sheetShapeDrawingGeometry } from '../sheet-shapes/sheet-shape-placement.ts'
import { createSheetSelectionAxisIndexes } from '../sheet-workbench/sheet-selection.ts'
import { resolveSlicerAnchorBounds, slicerGeometryWithBounds } from '../slicer/slicer-drawing.ts'

const marker = ({ row, column, rowOffset, columnOffset }: SheetShapeMarker): SheetImageAnchor =>
  ({ row, column, offsetY: rowOffset, offsetX: columnOffset })

/** Row sorting follows the start marker of a record, provided the object fits the sorted columns.
 * A two-cell marker in a hidden column still owns that column. Fixed-size objects use projected width. */
export function planSortedDrawings(sheet: SpreadsheetSheet, range: CellRange, destinations: Uint32Array, workbook?: WorkbookModel) {
  if (!sheet.images?.length && !sheet.shapes?.length && !workbook?.slicers?.some(item => item.hostSheetId === sheet.id)) return
  const filtered = [...(sheet.autoFilter?.filteredRows ?? []), ...(workbook?.tables ?? [])
    .filter(table => table.sheetId === sheet.id).flatMap(table => table.autoFilter?.filteredRows ?? [])]
  const axes = createSheetSelectionAxisIndexes({ ...sheet, rowCount: 1_048_576, columnCount: 16_384 }, filtered)
  const lastRow = Math.max(range.endRow, (sheet.rowCount ?? axes.rows.count) - 1)
  const grouped = new Set(sheet.drawingState?.groups.flatMap(group => group.members.map(member => member.kind + ':' + member.id)))
  const within = 1e-6
  function move(from: SheetImageAnchor, size: { width: number; height: number }, to?: SheetImageAnchor) {
    if (from.row < range.startRow || from.row > range.endRow || from.column < range.startCol || from.column > range.endCol) return
    const row = destinations[from.row - range.startRow]!
    if (row === from.row) return
    if (to ? to.column > range.endCol && (to.column !== range.endCol + 1 || to.offsetX > within)
      : sheetImageProjectAnchor(axes, from).left + size.width > axes.columns.offset(range.endCol + 1) + within) return

    const rows = axes.rows, height = rows.size(row), sourceHeight = rows.size(from.row)
    const extent = to ? rows.offset(to.row) + to.offsetY - rows.offset(from.row) - from.offsetY : size.height
    const contained = extent > 0 && from.offsetY + extent <= sourceHeight
    const offsetY = contained ? Math.min(from.offsetY, Math.max(0, height - extent)) : from.offsetY >= height ? 0 : from.offsetY
    const anchor = { ...from, row, offsetY }
    if (!to) return { anchor }

    // At the worksheet edge the last marker can hold an overhang. Restore it on the reverse sort.
    const endRow = to.row + row - from.row
    let endAnchor = { ...to, row: endRow }
    if (contained || endRow > lastRow || to.row === lastRow && to.offsetY >= rows.size(lastRow)) {
      const bottom = contained ? rows.offset(row) + offsetY + extent
        : endRow > lastRow ? rows.offset(lastRow + 1) + rows.offset(to.row) + to.offsetY - rows.offset(lastRow + 1 + from.row - row)
          : rows.offset(endRow + 1) + to.offsetY - rows.size(lastRow)
      const end = Math.min(lastRow, rows.locate(bottom))
      endAnchor = { ...to, row: end, offsetY: bottom - rows.offset(end) }
    }
    return { anchor, endAnchor }
  }

  const images = sheet.images?.map(image => {
    if (image.anchorType === SheetDrawingAnchorTypes.None || grouped.has('image:' + image.id)) return image
    const size = sheetImageAxisSwapped(image.rotation) ? { width: image.size.height, height: image.size.width } : image.size
    const change = move(image.anchor, size, image.anchorType === SheetDrawingAnchorTypes.Both ? image.endAnchor : undefined)
    return change ? reprojectSheetImageAffine(image, { ...image, ...change }, axes, axes) : image
  })
  const shapes = sheet.shapes?.map(shape => {
    const placement = shape.placement
    if (!placement || placement.kind === SheetShapePlacementKinds.None || grouped.has('shape:' + shape.id)) return shape
    const change = move(marker(placement.from), placement.kind === SheetShapePlacementKinds.Position ? placement : shape.geometry,
      placement.kind === SheetShapePlacementKinds.Both ? marker(placement.to) : undefined)
    if (!change) return shape
    const from = sheetImagePublicMarker(change.anchor)
    const next = { ...shape, placement: placement.kind === SheetShapePlacementKinds.Both
      ? { ...placement, from, to: sheetImagePublicMarker(change.endAnchor!) } : { ...placement, from } }
    next.geometry = sheetShapeDrawingGeometry(next, axes)
    return next
  })
  const slicers = workbook?.slicers?.map(item => {
    const drawing = item.drawing
    if (item.hostSheetId !== sheet.id || !drawing || drawing.anchorType === SheetShapePlacementKinds.None
      || grouped.has(item.type + ':' + item.id)) return item
    const change = move(drawing.from, resolveSlicerAnchorBounds(item, axes),
      drawing.anchorType === SheetShapePlacementKinds.Both ? drawing.to : undefined)
    if (!change) return item
    const next = { ...item, position: { ...item.position, row: change.anchor.row }, revision: item.revision + 1,
      drawing: { ...drawing, from: change.anchor, to: change.endAnchor ?? drawing.to } }
    next.layout = resolveSlicerAnchorBounds(next, axes)
    if (item.drawingGeometry && next.layout.width > 0 && next.layout.height > 0) {
      next.drawingGeometry = slicerGeometryWithBounds(item.drawingGeometry, next.layout)
    }
    return next
  })
  return () => {
    if (images) sheet.images = images
    if (shapes) sheet.shapes = shapes
    if (slicers && workbook) workbook.slicers = slicers
  }
}
