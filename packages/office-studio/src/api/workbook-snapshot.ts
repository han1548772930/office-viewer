import type { WorkbookModel } from '../domain/model'
import { normalizeSheetZoomRatio } from '../domain/sheet-zoom.ts'
import { workbookWithPublicSheetImages, type UniverWorkbookData } from '../features/sheet-images/sheet-image-public'
import { documentToPublicSnapshot } from './document-output'
import { SHEET_SPARKLINE_PLUGIN, serializeWorkbookSparklineResource } from '../features/sparkline/sparkline-resources'
import { serializeWorkbookOutlineResource } from '../features/sheet-outline/sheet-outline-resources'
import { SHEET_OUTLINE_PLUGIN } from '../features/sheet-outline/sheet-outline-types'
import { writeOfficeEmbedPublicResources, writeOfficeEmbedPublicWorkbookTabs } from '../features/embedding/office-embed-public'
import { readChartSheet, SHEET_TYPES } from '../features/charts/chart-sheet-model.ts'

/** Pure projection shared by Facade and local conversion. The caller owns
 * permission/capture checks; projecting content never marks a unit saved. */
export function workbookToPublicSnapshot(workbook: WorkbookModel): UniverWorkbookData {
  const snapshot = workbookWithPublicSheetImages(workbook, { encodeDocument: document => documentToPublicSnapshot(document, 0) })
  snapshot.resources = [...(snapshot.resources ?? []).filter(resource => resource.name !== SHEET_SPARKLINE_PLUGIN && resource.name !== SHEET_OUTLINE_PLUGIN),
    { name: SHEET_SPARKLINE_PLUGIN, data: JSON.stringify(serializeWorkbookSparklineResource(workbook)) },
    { name: SHEET_OUTLINE_PLUGIN, data: JSON.stringify(serializeWorkbookOutlineResource(workbook)) }]
  for (const sheet of workbook.sheets) {
    const output = snapshot.sheets[sheet.id]!, chartSheet = readChartSheet(sheet)
    output.mergeData = sheet.mergedRanges.map(range => ({ startRow: range.startRow, endRow: range.endRow,
      startColumn: range.startCol, endColumn: range.endCol }))
    const fitting = !!chartSheet && (sheet.zoomToFit ?? chartSheet.zoomToFit) !== false
    output.zoomRatio = fitting && typeof sheet.zoom === 'number' && Number.isFinite(sheet.zoom) && sheet.zoom > 0
      ? sheet.zoom : normalizeSheetZoomRatio(sheet.zoom)
    if (chartSheet) { output.type = SHEET_TYPES.CHART; output.zoomToFit = fitting ? 1 : 0 }
  }
  snapshot.resources = writeOfficeEmbedPublicResources(workbook, snapshot.resources)
  writeOfficeEmbedPublicWorkbookTabs(workbook, snapshot.sheets)
  return snapshot
}
