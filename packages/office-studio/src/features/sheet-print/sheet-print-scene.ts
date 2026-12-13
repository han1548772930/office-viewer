import { monochromeSheetPrintPage } from './sheet-print-monochrome.ts'
import type { WorkbookModel } from '../../domain/model.ts'
import type { SheetImageResource } from '../../domain/sheet-images.ts'
import type { DrawCommand, RenderRect, RenderScene } from '../../rendering/contracts.ts'
import { intersectRect } from '../../rendering/geometry.ts'
import { createSpreadsheetScene } from '../../rendering/spreadsheet/scene.ts'
import { columnLabel } from '../../rendering/spreadsheet/layout.ts'
import { sheetImageDrawCommands, sheetImagePaneLayouts } from '../sheet-images/sheet-image-layout.ts'
import { drawingPaintOrder } from '../drawing-groups/index.ts'
import { createSheetDrawingScene } from '../sheet-drawings/sheet-drawing-host.ts'
import { sheetPrintVisibility } from './sheet-print-drawings.ts'
import { paintSheetWatermarkViewport, type SheetWatermarkRasterTile } from '../sheet-watermark/sheet-watermark-raster.ts'
import { sheetPrintHeaderFooterCommands } from './sheet-print-header-footer.ts'
import { nativePrintHeaderCommands, type PreparedNativePrintHeader } from './sheet-print-native-header.ts'
import { SheetPrintError } from './sheet-print-model.ts'
import type { SheetPrintPage, SheetPrintPlan, SheetPrintTaskOptions } from './sheet-print-layout.ts'
import { assertSheetPrintTask } from './sheet-print-layout.ts'
import type { SparklinePreparedBatch, SparklineWorkbookContext } from '../sparkline/sparkline-compute-types.ts'
import type { ConditionalFormatStatistics } from '../conditional-formatting/conditional-format-statistics.ts'
import type { ConditionalFormatFormulaReader } from '../conditional-formatting/conditional-format-expressions.ts'
import { conditionalRuleExpressions } from '../conditional-formatting/conditional-format-expressions.ts'
import { conditionalViewportAreas } from '../../rendering/spreadsheet/conditional-areas.ts'

export interface SheetPrintSceneResources {
  workbook: WorkbookModel; plan: SheetPrintPlan; now: Date; locale?: string
  printMode?(sheetId: string): { draft: boolean; blackAndWhite: boolean } | undefined
  reservePrintPixels?(bytes: number): () => void
  imageSource(resource: SheetImageResource): CanvasImageSource | undefined
  canViewCell?(sheetId: string, row: number, column: number): boolean
  canReadSource?(sheetId: string, range: import('../../domain/model.ts').CellRange, unitId?: string): boolean
  sparklineContext?: SparklineWorkbookContext
  sparklineSamples?: ReadonlyMap<string, SparklinePreparedBatch>
  conditionalStatistics?: ReadonlyMap<string, ConditionalFormatStatistics>
  prepareConditionalPage?(page: SheetPrintPage): Promise<ConditionalFormatFormulaReader>
  checkboxState?(sheetId: string, row: number, column: number): { checked: boolean } | undefined
  assertGrid?(page: SheetPrintPage): void
  assertOverlays?(sheetId: string): void
  overlayCommands?: ReadonlyMap<string, readonly DrawCommand[]>
  commentCommands?(page: SheetPrintPage): readonly DrawCommand[]
  nativeErrorText?: ReadonlyMap<string, string>
  nativeHeaders?: ReadonlyMap<string, PreparedNativePrintHeader>
  watermark(page: SheetPrintPage): SheetWatermarkRasterTile | undefined
}
export interface SheetPrintPageScene { scene: RenderScene; dispose(): void }
function project(command: DrawCommand, from: RenderRect, to: RenderRect): DrawCommand | undefined {
  const clip = intersectRect(command.clip ?? from, from)
  if (clip.width <= 0 || clip.height <= 0) return undefined
  const dx = to.x - from.x, dy = to.y - from.y, matrix = command.matrix ?? { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 }
  return { ...command, matrix: { ...matrix, e: matrix.e + dx, f: matrix.f + dy }, clip: { ...clip, x: clip.x + dx, y: clip.y + dy } }
}
export function sheetPrintConditionalAreas(resources: Pick<SheetPrintSceneResources, 'plan'>, page: SheetPrintPage) {
  const sheet = resources.plan.sheets.get(page.sheetId)
  if (!sheet) throw new SheetPrintError('SHEET_PRINT_STALE', '打印工作表已改变。')
  return page.fragments.flatMap(fragment => conditionalViewportAreas(sheet.geometry, {
    width: sheet.geometry.headerWidth + fragment.rect.width, height: sheet.geometry.headerHeight + fragment.rect.height,
    zoom: page.scale, scrollLeft: fragment.sourceX * page.scale, scrollTop: fragment.sourceY * page.scale,
  }))
}
export function createSheetPrintPageScene(resources: SheetPrintSceneResources, page: SheetPrintPage, options: SheetPrintTaskOptions & { watermarkPixelRatio?: number; watermarkCanvas?: HTMLCanvasElement; watermarkVersion?: number; conditionalFormatFormulas?: ConditionalFormatFormulaReader } = {}): SheetPrintPageScene {
  assertSheetPrintTask(options)
  const sheet = resources.plan.sheets.get(page.sheetId)
  if (!sheet) throw new SheetPrintError('SHEET_PRINT_SOURCE', '分页对应的工作表不存在。')
  if (page.fragments.length) {
    resources.assertOverlays?.(page.sheetId)
    resources.assertGrid?.(page)
  }
  const mode = resources.printMode?.(page.sheetId) ?? resources.plan.settings.sheets?.[page.sheetId]
  const draft = mode?.draft === true, blackAndWhite = mode?.blackAndWhite === true
  const { geometry } = sheet, commands: DrawCommand[] = [{ kind: 'rect', x: 0, y: 0, width: page.size.w, height: page.size.h, fill: '#ffffff' }],
    drawings = !draft && page.fragments.length ? createSheetDrawingScene(resources.workbook, page.sheetId) : undefined,
    visible = draft ? () => false : sheetPrintVisibility(resources.workbook, page.sheetId),
    drawingOrder = drawings && drawingPaintOrder(drawings)
  if (page.fragments.length && resources.prepareConditionalPage && !options.conditionalFormatFormulas && sheet.sheet.conditionalFormats?.some(rule => conditionalRuleExpressions(rule).length)) {
    throw new SheetPrintError('SHEET_PRINT_STALE', '打印页面的条件格式公式尚未准备。')
  }
  let cells = 0
  for (const fragment of page.fragments) {
    const rows = geometry.rows.visible(fragment.sourceY, fragment.sourceY + fragment.rect.height / page.scale, fragment.range.startRow, fragment.range.endRow + 1),
      columns = geometry.columns.visible(fragment.sourceX, fragment.sourceX + fragment.rect.width / page.scale, fragment.range.startCol, fragment.range.endCol + 1)
    cells += rows.length * columns.length
    if (cells > 250000) throw new SheetPrintError('SHEET_PRINT_LIMIT', '单页可见单元格超过绘制预算，请调整适页或打印区域。')
    const from = { x: geometry.headerWidth, y: geometry.headerHeight, width: fragment.rect.width, height: fragment.rect.height },
      viewport = { width: from.x + from.width, height: from.y + from.height, zoom: page.scale, scrollLeft: fragment.sourceX * page.scale, scrollTop: fragment.sourceY * page.scale },
      imageCommands = draft ? [] : sheetImageDrawCommands(sheetImagePaneLayouts(geometry, viewport).filter(layout => visible('image', layout.image)), resources.imageSource),
      scene = createSpreadsheetScene(geometry, viewport, { activeCell: '', selectedCells: [], suppressFillHandle: true, gridlinesColor: '#d6d8db',
        printing: true, printDraft: draft, printBlackAndWhite: blackAndWhite, printErrorText: resources.nativeErrorText?.get(page.sheetId),
        region: resources.locale, imageSource: resources.imageSource, imageCommands, drawingOrder, overlayCommands: draft ? undefined : resources.overlayCommands?.get(page.sheetId),
        conditionalFormatScopes: resources.conditionalStatistics?.get(page.sheetId)?.read,
        conditionalFormatFormulas: options.conditionalFormatFormulas,
        canViewCell: resources.canViewCell ? (row, col) => resources.canViewCell!(page.sheetId, row, col) : undefined,
        checkboxStaticState: resources.checkboxState ? (row, col) => resources.checkboxState!(page.sheetId, row, col) : undefined,
        sparklineContext: { ...resources.sparklineContext, sheets: resources.plan.sourceSheets, metadata: resources.workbook.metadata,
          tables: resources.workbook.tables, formulaWorkbook: resources.workbook,
          preparedSamples: resources.sparklineSamples?.get(page.sheetId)?.samples,
          preparedGroups: resources.sparklineSamples?.get(page.sheetId)?.groups, suppressUnprepared: resources.sparklineSamples !== undefined,
          suppressUnpreparedHeavy: true,
          canReadSource: resources.canReadSource ? (source, range, unitId) => resources.canReadSource!(source.id, range, unitId) : undefined },
      })
    for (const command of scene.commands) { const projected = project(command, from, fragment.rect); if (projected) commands.push(projected) }
    if (page.render.rowColumnHeadings) {
      const firstX = Math.min(...page.fragments.map(item => item.rect.x)), firstY = Math.min(...page.fragments.map(item => item.rect.y))
      if (fragment.rect.x === firstX) for (const row of rows) commands.push({ kind: 'text', text: String(row + 1), x: firstX - 7,
        y: fragment.rect.y + (geometry.rows.offset(row) - fragment.sourceY + geometry.rows.size(row) / 2) * page.scale,
        font: '11px Arial', color: '#1f2937', align: 'right', baseline: 'middle', clip: { x: firstX - 40, y: fragment.rect.y, width: 40, height: fragment.rect.height } })
      if (fragment.rect.y === firstY) for (const column of columns) commands.push({ kind: 'text', text: columnLabel(column),
        x: fragment.rect.x + (geometry.columns.offset(column) - fragment.sourceX + geometry.columns.size(column) / 2) * page.scale, y: firstY - 11,
        font: '11px Arial', color: '#1f2937', align: 'center', baseline: 'middle', clip: { x: fragment.rect.x, y: firstY - 22, width: fragment.rect.width, height: 22 } })
    }
    assertSheetPrintTask(options)
  }
  for (const command of resources.commentCommands?.(page) ?? []) commands.push(command)
  const fieldContext = { page, workbookName: resources.workbook.name, now: resources.now, locale: resources.locale }, nativeHeader = resources.nativeHeaders?.get(page.sheetId)
  commands.push(...(nativeHeader ? nativePrintHeaderCommands(fieldContext, nativeHeader,
    page.sheetNumber - (resources.plan.settings.sheets?.[page.sheetId]?.firstPageNumber ?? 1), resources.imageSource) : sheetPrintHeaderFooterCommands(fieldContext)))
  let watermarkCanvas: HTMLCanvasElement | undefined, releaseMonochrome: (() => void) | undefined
  try {
    const tile = resources.watermark(page)
    if (tile) {
      watermarkCanvas = options.watermarkCanvas ?? document.createElement('canvas'); paintSheetWatermarkViewport(watermarkCanvas, tile, page.size.w, page.size.h, options.watermarkPixelRatio)
      commands.push({ kind: 'image', x: 0, y: 0, width: page.size.w, height: page.size.h, source: watermarkCanvas, sourceVersion: options.watermarkVersion })
    }
    if (blackAndWhite) releaseMonochrome = monochromeSheetPrintPage(commands, resources.reservePrintPixels)
    assertSheetPrintTask(options)
    return { scene: { width: page.size.w, height: page.size.h, background: '#ffffff', commands }, dispose() { releaseMonochrome?.(); if (watermarkCanvas && !options.watermarkCanvas) { watermarkCanvas.width = watermarkCanvas.height = 1; watermarkCanvas = undefined } } }
  } catch (reason: unknown) { releaseMonochrome?.(); if (watermarkCanvas && !options.watermarkCanvas) watermarkCanvas.width = watermarkCanvas.height = 1; throw reason }
}
