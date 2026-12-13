import { printableFrame, sheetPrintVisibility } from './sheet-print-drawings.ts'
import { sheetImageFrame } from '../sheet-images/sheet-image-placement.ts'
import type { DocumentTextWorkerFactories } from '../document/layout/document-text-preparation.ts'
import type { CellRange, SparklineSpec, WorkbookModel } from '../../domain/model.ts'
import type { ExcelSheetView } from '../../services/excelViewAdapter.ts'
import type { SheetPrintSelection, SheetPrintSettings } from '../../domain/sheet-print.ts'
import type { SheetImageResource } from '../../domain/sheet-images.ts'
import type { SheetWatermarkModel, SheetWatermarkUser } from '../../domain/sheet-watermark.ts'
import type { DrawCommand } from '../../rendering/contracts.ts'
import { drawingAffineBounds, multiplyDrawingAffine } from '../../domain/drawing-affine.ts'
import { OfficeComputeClient } from '../../compute/client.ts'
import { GRID_HEADER_HEIGHT, GRID_HEADER_WIDTH, parseAddress } from '../../rendering/spreadsheet/layout.ts'
import { sheetCellTextFont } from '../sheet-workbench/sheet-cell-text-layout.ts'
import { sheetCellRichTextRunView } from '../sheet-workbench/sheet-cell-rich-text-style.ts'
import { canViewProtectedRanges, canViewWorksheetProtection } from '../sheet-protection/range-protection.ts'
import { readSheetImageResources, decodeSheetImageSource } from '../sheet-images/sheet-image-io.ts'
import { sheetImageRenderResourceKey } from '../sheet-images/sheet-image-render-cache.ts'
import { sheetImageGeometryRange } from '../sheet-images/sheet-image-layout.ts'
import { chartRenderCommands } from '../charts/chart-engine.ts'
import type { ChartThemeRegistry } from '../charts/chart-theme-registry.ts'
import { ChartStatisticsService, prepareChartReadPermissionGuard, type ChartReadPermissionGuard } from '../charts/services/chart-statistics-service.ts'
import { chartDrawingWorldBounds } from '../charts/chart-drawing-affine.ts'
import { assertSlicerSourceReadPermission } from '../slicer/slicer-permissions.ts'
import { SlicerMemberQueryService, type SlicerDisplayMember } from '../slicer/slicer-member-query.ts'
import { resolveSlicerBounds, slicerDrawingGeometry } from '../slicer/slicer-drawing.ts'
import { slicerMemberViewport } from '../slicer/slicer-member-viewport.ts'
import { slicerObjectDrawCommands, slicerObjectLayouts, type SlicerCanvasControl } from '../slicer/slicer-renderer.ts'
import { SparklineSamplesService } from '../sparkline/sparkline-samples-service.ts'
import type { SparklinePreparedBatch, SparklineWorkbookContext } from '../sparkline/sparkline-compute-types.ts'
import { prepareSheetWatermarkRasterTile, type SheetWatermarkRasterTile } from '../sheet-watermark/sheet-watermark-raster.ts'
import { normalizeSheetWatermarkUser } from '../sheet-watermark/sheet-watermark-model.ts'
import { SheetPrintError } from './sheet-print-model.ts'
import { prepareSheetPrintComments, type SheetPrintCommentPages } from './sheet-print-comments.ts'
import { normalizeDefaultNoteSize } from '../sheet-workbench/sheet-note-options.ts'
import { planSheetPrint, assertSheetPrintTask, yieldSheetPrint, waitSheetPrint as wait, type SheetPrintPage, type SheetPrintPlan, type SheetPrintTaskOptions } from './sheet-print-layout.ts'
import type { SheetPrintSceneResources } from './sheet-print-scene.ts'
import { createSheetPrintCheckboxReader } from './sheet-print-checkbox.ts'
import { prepareSheetPrintShapeAsync } from './sheet-print-shapes.ts'
import { readLegacyPrintFields } from '../../parser/workbookPrintSettings.ts'
import { unresolvedSheetPrintSource, sheetPrintNativeHeader } from './sheet-print-office-source.ts'
import { nativePrintHeaderFont, nativePrintHeaderResources, type PreparedNativePrintHeader } from './sheet-print-native-header.ts'
import { sheetShapePictureResources } from '../sheet-shapes/sheet-shape-media.ts'
import { sheetShapeDrawingGeometry, sheetShapeFrame } from '../sheet-shapes/sheet-shape-placement.ts'
import { isSheetCellImageVisible, sheetCellBodyContent } from '../sheet-images/sheet-cell-body-content.ts'
import { effectiveFormulaImage, formulaImageCellId } from '../formula/formula-presentation.ts'
import { readOfficeOleResource } from '../attachments/office-ole-resource'
import { readOfficeOleOccurrence } from '../../domain/office-ole-attachment'
import { prepareConditionalFormatStatistics, type ConditionalFormatStatistics } from '../conditional-formatting/conditional-format-statistics.ts'
import { ConditionalFormatExpressions, conditionalRuleExpressions, type ConditionalFormatFormulaReader } from '../conditional-formatting/conditional-format-expressions.ts'
import { sheetPrintConditionalAreas } from './sheet-print-scene.ts'

export interface SheetPrintPreparationOptions extends SheetPrintTaskOptions, DocumentTextWorkerFactories {
  formulaWorkerFactory?: () => import('../../compute/client.ts').ComputeWorkerPort
  activeSheetId?: string; selections?: readonly SheetPrintSelection[]; ignorePrintArea?: boolean; userId?: string; user?: SheetWatermarkUser; locale?: string; modelRevision?: number
  chartStatisticsService?: ChartStatisticsService; slicerMemberQueryService?: SlicerMemberQueryService
  sparklineSamplesService?: SparklineSamplesService; sparklineContext?: SparklineWorkbookContext
  assertSparklineCurrent?(): void
  canReadSparklineSource?(sheet: ExcelSheetView, range: CellRange, unitId?: string): boolean
  chartThemes?: ChartThemeRegistry
  assertPrintTargets?(targets: SheetPrintPlan['targets']): void
}
export interface PreparedSheetPrint extends SheetPrintSceneResources { readonly estimatedWorkingBytes: number; dispose(): void }
const intersects = (a: CellRange, b: CellRange) => a.startRow <= b.endRow && a.endRow >= b.startRow && a.startCol <= b.endCol && a.endCol >= b.startCol
const resourceKey = sheetImageRenderResourceKey
export async function prepareSheetPrint(workbook: WorkbookModel, settings: SheetPrintSettings, options: SheetPrintPreparationOptions = {}): Promise<PreparedSheetPrint> {
  const chartThemeRevision = options.chartThemes?.revision.value
  const sourceCurrent = options.current
  options = { ...options, defaultNoteSize: normalizeDefaultNoteSize(options.defaultNoteSize), current: () => (!sourceCurrent || sourceCurrent()) && options.chartThemes?.revision.value === chartThemeRevision }
  assertSheetPrintTask(options)
  const maximum = options.maxWorkingBytes ?? 256 * 1024 * 1024
  if (!Number.isSafeInteger(maximum) || maximum < 1024 * 1024) throw new SheetPrintError('SHEET_PRINT_LIMIT', '打印工作内存预算无效或过小。')
  const now = new Date(), plan = await planSheetPrint(workbook, settings, options), userId = options.userId ?? 'local-user', user = normalizeSheetWatermarkUser(options.user ?? { name: userId, uid: userId })
  const printModes = new Map([...plan.sheets.keys()].map(id => {
    const local = plan.settings.sheets?.[id]
    return [id, Object.freeze({ draft: local?.draft === true, blackAndWhite: local?.blackAndWhite === true })] as const
  }))
  const visibility = new Map<string, ReturnType<typeof sheetPrintVisibility>>()
  const visible = (sheetId: string) => {
    let predicate = visibility.get(sheetId)
    if (!predicate) { predicate = sheetPrintVisibility(workbook, sheetId); visibility.set(sheetId, predicate) }
    return predicate
  }
  // The painted value comes from the merge owner even when only a covered
  // column is printed. Authorize its whole range without enlarging the page.
  const assertGridTargets = (targets: SheetPrintPlan['targets']) => {
    if (!options.assertPrintTargets) return
    const requested = targets.map(target => ({ ...target, range: { ...target.range } }))
    const bySheet = new Map<string, CellRange[]>()
    for (const { sheetId, range } of targets) {
      const ranges = bySheet.get(sheetId) ?? []
      ranges.push(range); bySheet.set(sheetId, ranges)
    }
    for (const [sheetId, ranges] of bySheet) {
      if (!grids.has(sheetId)) continue
      const sheet = workbook.sheets.find(item => item.id === sheetId)
      for (const merge of sheet?.mergedRanges ?? []) {
        if (!ranges.some(range => intersects(range, merge))) continue
        if (ranges.some(range => range.startRow <= merge.startRow && range.endRow >= merge.endRow
          && range.startCol <= merge.startCol && range.endCol >= merge.endCol)) continue
        requested.push({ sheetId, range: { ...merge } })
      }
    }
    options.assertPrintTargets(requested)
  }
  const grids = new Set(plan.pages.filter(page => page.fragments.length).map(page => page.sheetId))
  assertGridTargets(plan.targets); assertSheetPrintTask(options)
  const sources = new Map<string, HTMLImageElement>(), ownedImages = new Set<HTMLImageElement>(), tiles = new Map<SheetWatermarkModel, SheetWatermarkRasterTile>(),
    pageTiles = new Map<string, SheetWatermarkRasterTile>(), overlays = new Map<string, DrawCommand[]>(), media = new Map<string, SheetImageResource>(), fonts = new Set<string>(['13px Arial']), shapeCanvases = new Set<HTMLCanvasElement>(),
    shapes: Array<{ sheetId: string; shape: NonNullable<WorkbookModel['sheets'][number]['shapes']>[number] }> = []
  const sparklineContext: SparklineWorkbookContext = { ...options.sparklineContext, sheets: plan.sourceSheets,
    metadata: workbook.metadata, tables: workbook.tables, formulaWorkbook: workbook }
  const sparklineRequests = new Map<string, Set<SparklineSpec>>(), sparklineSamples = new Map<string, SparklinePreparedBatch>()
  const conditionalStatistics = new Map<string, ConditionalFormatStatistics>()
  let commentPages: SheetPrintCommentPages | undefined
  const nativeErrorText = new Map<string, string>()
  const nativeHeaders = new Map<string, PreparedNativePrintHeader>()
  let conditionalExpressions: ConditionalFormatExpressions | undefined, conditionalSheet: string | undefined
  let conditionalReserved = 0
  let conditionalQueue = Promise.resolve()
  let disposed = false, residentBytes = 0, localClient: OfficeComputeClient | undefined, localCharts: ChartStatisticsService | undefined, localSlicers: SlicerMemberQueryService | undefined
  const mediaController = new AbortController(), abortMedia = () => mediaController.abort()
  options.signal?.addEventListener('abort', abortMedia, { once: true })
  if (options.signal?.aborted) abortMedia()
  const current = () => !disposed && !options.signal?.aborted && (!options.current || options.current())
  const chartReadGuards: ChartReadPermissionGuard[] = []
  const slicerGuards = new Map<string, Array<() => void>>()
  const overlayRanges = new Map<string, CellRange[]>()
  const captureOverlay = (sheetId: string, range: CellRange) => {
    options.assertPrintTargets?.([{ sheetId, range: { ...range } }])
    assertCurrent()
    assertRead(sheetId, range)
    const ranges = overlayRanges.get(sheetId) ?? []
    ranges.push({ ...range }); overlayRanges.set(sheetId, ranges)
  }
  // Freeze the authorized spatial identity independently of the public plan.
  // Header numbering and appendix pagination may change during preparation.
  const pageKey = (page: SheetPrintPage) => JSON.stringify([page.sheetId, page.scale, page.fragments])
  const pageBindings = new Map<string, string>()
  const assertGrid = (page: SheetPrintPage) => {
    assertCurrent()
    if (pageBindings.get(page.id) !== pageKey(page)) throw new SheetPrintError('SHEET_PRINT_STALE', '打印页网格或来源已改变。')
    assertGridTargets(page.fragments.map(fragment => ({ sheetId: page.sheetId, range: fragment.range })))
    if (pageBindings.get(page.id) !== pageKey(page)) throw new SheetPrintError('SHEET_PRINT_STALE', '打印页网格或来源已改变。')
    for (const fragment of page.fragments) assertRead(page.sheetId, fragment.range)
    assertCurrent()
  }
  const assertOverlays = (sheetId: string) => {
    assertCurrent()
    const ranges = overlayRanges.get(sheetId)
    if (ranges?.length) {
      options.assertPrintTargets?.(ranges.map(range => ({ sheetId, range: { ...range } })))
      for (const range of ranges) assertRead(sheetId, range)
    }
    for (const guard of slicerGuards.get(sheetId) ?? []) guard()
    assertCurrent()
  }
  const task = { ...options, signal: mediaController.signal, current }, assertCurrent = () => {
    assertSheetPrintTask(task)
    options.assertSparklineCurrent?.()
    for (const guard of chartReadGuards) guard.assertAllowed()
  }
  const canRead = (sheetId: string, ranges: CellRange[]) => {
    const sheet = workbook.sheets.find(sheet => sheet.id === sheetId)
    return !!sheet && canViewWorksheetProtection(sheet, userId) && canViewProtectedRanges(sheet, ranges, userId)
  }
  const assertRead = (sheetId: string, range: CellRange) => {
    const sheet = workbook.sheets.find(sheet => sheet.id === sheetId), merged = sheet?.mergedRanges.filter(merge => intersects(merge, range)) ?? []
    if (!canRead(sheetId, [range, ...merged])) throw new SheetPrintError('SHEET_PRINT_PERMISSION', '没有查看打印内容或其完整来源的权限。')
  }
  const canReadSparkline = (sheet: ExcelSheetView, range: CellRange, unitId?: string): boolean => {
    assertCurrent()
    if (options.canReadSparklineSource) return options.canReadSparklineSource(sheet, range, unitId)
    if (unitId === undefined || unitId === workbook.id) { assertRead(sheet.id, range); return true }
    const external = sparklineContext.externalWorkbooks?.find(book => book.unitId === unitId)
    const source = external?.formulaWorkbook?.sheets.find(item => item.id === sheet.id) ?? external?.sheets.find(item => item.id === sheet.id)
    return !!source && canViewWorksheetProtection(source, userId) && canViewProtectedRanges(source, [range], userId)
  }
  // An appendix-only sheet uses one owner as an authorization target. It
  // has no grid fragments and must not start cell, drawing or statistics jobs.
  const selected = (sheetId: string, range: CellRange) => grids.has(sheetId) && plan.targets.some(target => target.sheetId === sheetId && intersects(target.range, range))
  const budget = (bytes: number) => { if (!Number.isSafeInteger(bytes) || bytes < 0 || residentBytes + bytes > maximum) throw new SheetPrintError('SHEET_PRINT_LIMIT', '字体、图片、图表或水印超过打印内存预算。') }
  const client = () => localClient ??= options.computeClientFactory?.({ memoryBudgetBytes: maximum }) ?? new OfficeComputeClient({ memoryBudgetBytes: maximum })
  const charts = () => {
    if (options.chartStatisticsService) return options.chartStatisticsService
    if (!localCharts) { localCharts = new ChartStatisticsService(client(), { memoryBudgetBytes: maximum }); localCharts.setDocumentRevision(workbook.id!, options.modelRevision ?? 0) }
    return localCharts
  }
  const slicers = () => options.slicerMemberQueryService ?? (localSlicers ??= new SlicerMemberQueryService({ computeClient: client(), memoryBudgetBytes: maximum }))
  const dispose = () => {
    if (disposed) return
    abortMedia(); options.signal?.removeEventListener('abort', abortMedia)
    disposed = true; for (const image of ownedImages) image.src = ''; ownedImages.clear(); sources.clear()
    for (const tile of tiles.values()) tile.canvas.width = tile.canvas.height = 1; tiles.clear(); pageTiles.clear(); overlays.clear()
    for (const canvas of shapeCanvases) canvas.width = canvas.height = 1; shapeCanvases.clear()
    chartReadGuards.length = 0; slicerGuards.clear(); visibility.clear(); overlayRanges.clear(); pageBindings.clear()
    sparklineSamples.clear(); sparklineRequests.clear()
    conditionalStatistics.clear()
    nativeHeaders.clear(); nativeErrorText.clear(); commentPages?.clear()
    conditionalExpressions?.dispose(); conditionalExpressions = undefined; conditionalReserved = 0
    localCharts?.dispose(); localSlicers?.dispose(); localClient?.dispose()
  }
  try {
    for (const page of plan.pages) {
      if (!page.fragments.length) continue
      const key = pageKey(page), bytes = key.length * 2
      budget(bytes); residentBytes += bytes
      pageBindings.set(page.id, key)
    }
    for (const target of plan.targets) assertRead(target.sheetId, target.range)
    for (const [sheetId, sheet] of plan.sheets) {
      const draft = printModes.get(sheetId)?.draft === true
      const native = sheetPrintNativeHeader(workbook, sheetId, settings, true)
      const legacy = readLegacyPrintFields(workbook.sheets.find(item => item.id === sheetId)?.metadata?.printOfficeSource)
      const mode = plan.settings.sheets?.[sheetId]?.printErrors ?? legacy?.printErrors
      const replacement = mode === 'blank' ? '' : mode === 'dash' ? '--' : mode === 'NA' ? '#N/A' : undefined
      if (replacement !== undefined) nativeErrorText.set(sheetId, replacement)
      const unresolved = unresolvedSheetPrintSource(workbook, sheetId, settings, !!native, sheet.usesPrintArea, legacy !== undefined && (!legacy.cellComments || plan.settings.sheets?.[sheetId]?.cellComments !== undefined))
      if (unresolved.length) throw new SheetPrintError('SHEET_PRINT_NATIVE_UNRESOLVED', `此工作表仍有未解析的Office打印语义：${unresolved.join('、')}。源数据已保留。`)
      if (native) {
        const prepared = nativePrintHeaderResources(native.header, native.native, native.edited, draft)
        nativeHeaders.set(sheetId, prepared)
        for (const resource of prepared.images.values()) {
          if (!media.has(resourceKey(resource))) { budget(resource.source.length * 2); residentBytes += resource.source.length * 2; media.set(resourceKey(resource), resource) }
        }
        for (const sections of Object.values(native.header.sections)) for (const runs of sections) for (const run of runs) fonts.add(nativePrintHeaderFont(run))
      }
      if (!grids.has(sheetId)) continue
      const statistics = await prepareConditionalFormatStatistics(sheet.sheet, {
        documentId: workbook.id ?? sheetId, modelRevision: options.modelRevision ?? 0, signal: mediaController.signal,
        assertCurrent, compute: client, memoryBudgetBytes: Math.max(1, maximum - residentBytes),
        canViewCell: (row, column) => {
          const merge = sheet.geometry.mergeAt(row, column)
          const range = merge ? { startRow: merge.startRow, endRow: merge.endRow, startCol: merge.startColumn, endCol: merge.endColumn }
            : { startRow: row, endRow: row, startCol: column, endCol: column }
          return canRead(sheetId, [range])
        },
      })
      assertCurrent(); budget(statistics.metrics.retainedBytes); residentBytes += statistics.metrics.retainedBytes
      conditionalStatistics.set(sheetId, statistics)
      for (const [address, cell] of Object.entries(sheet.sheet.cells)) {
        const position = parseAddress(address); if (!position) continue
        const merge = sheet.geometry.mergeAt(position.row, position.column), range = merge ? { startRow: merge.startRow, endRow: merge.endRow, startCol: merge.startColumn, endCol: merge.endColumn }
          : { startRow: position.row, endRow: position.row, startCol: position.column, endCol: position.column }
        if (merge && (position.row !== merge.startRow || position.column !== merge.startColumn)) continue
        if (!selected(sheetId, range)) continue
        if (sheet.geometry.rows.offset(range.endRow + 1) === sheet.geometry.rows.offset(range.startRow) || sheet.geometry.columns.offset(range.endCol + 1) === sheet.geometry.columns.offset(range.startCol)) continue
        fonts.add(sheetCellTextFont(cell).font)
        for (const run of cell.richText ?? []) fonts.add(sheetCellTextFont(sheetCellRichTextRunView(cell, run)).font)
        if (draft) continue
        const body = sheetCellBodyContent(cell)
        if (body) {
          for (const picture of body.images) {
            if (!isSheetCellImageVisible(picture)) continue
            media.set(resourceKey(picture.resource), picture.resource)
          }
        } else {
          const image = effectiveFormulaImage(cell, formulaImageCellId(sheetId, position.row, position.column))
          if (isSheetCellImageVisible(image)) media.set(resourceKey(image.resource), image.resource)
        }
        if (cell.sparkline) {
          const requested = sparklineRequests.get(sheetId) ?? new Set<SparklineSpec>()
          requested.add(cell.sparkline); sparklineRequests.set(sheetId, requested)
        }
      }
      if (draft) continue
      for (const shape of workbook.sheets.find(item => item.id === sheetId)?.shapes ?? []) {
        if (!visible(sheetId)('shape', shape) || !printableFrame(sheetShapeFrame(shape, sheet.geometry))) continue
        const geometry = sheetShapeDrawingGeometry(shape, sheet.geometry), bounds = drawingAffineBounds(geometry), range = { startRow: sheet.geometry.rows.locate(Math.max(0, bounds.top)), endRow: sheet.geometry.rows.locate(Math.max(0, bounds.top + bounds.height - 1e-7)),
          startCol: sheet.geometry.columns.locate(Math.max(0, bounds.left)), endCol: sheet.geometry.columns.locate(Math.max(0, bounds.left + bounds.width - 1e-7)) }
        if (!selected(sheetId, range)) continue
        captureOverlay(sheetId, range)
        shapes.push({ sheetId, shape: { ...shape, geometry } })
        const collectFonts = (data: typeof shape.shapeData) => {
          if (data?.text) for (const run of data.text.runs?.length ? data.text.runs : [data.text]) fonts.add(`${(run.italic ?? data.text.italic) ? 'italic ' : ''}${(run.bold ?? data.text.bold) ? 'bold ' : ''}${run.fontSize ?? data.text.fontSize ?? 14}px ${run.fontFamily ?? data.text.fontFamily ?? 'Arial'}`)
          for (const child of Object.values(data?.smartArt?.presentationShapes ?? {})) collectFonts(child.data)
        }
        if (readOfficeOleOccurrence(shape.metadata)) fonts.add('12px Arial')
        else { collectFonts(shape.shapeData); for (const resource of sheetShapePictureResources([shape])) media.set(resourceKey(resource), resource) }
      }
      for (const image of sheet.sheet.images ?? []) {
        if (!visible(sheetId)('image', image) || !printableFrame(sheetImageFrame(image, sheet.geometry))) continue
        const range = sheetImageGeometryRange(sheet.geometry, image)
        if (!selected(sheetId, range)) continue
        captureOverlay(sheetId, range); media.set(resourceKey(image.resource), image.resource)
      }
    }
    if (sparklineRequests.size) {
      const samplesService = options.sparklineSamplesService ?? new SparklineSamplesService(client())
      for (const [sheetId, specs] of sparklineRequests) {
        const batch = await samplesService.prepare(sparklineContext, sheetId, [...specs], { documentId: workbook.id!,
          modelRevision: options.modelRevision ?? 0, signal: mediaController.signal, assertCurrent, canReadSource: canReadSparkline,
          memoryBudgetBytes: Math.max(1, maximum - residentBytes), maxPoints: 8192, strictSources: true })
        assertCurrent()
        let bytes = 0
        for (const sample of batch.samples.values()) bytes += sample.samples.length * 8 + sample.x.byteLength + sample.flags.byteLength
          + sample.indices.byteLength + sample.sources.length * 128 + 256
        budget(bytes); residentBytes += bytes; sparklineSamples.set(sheetId, batch)
        await yieldSheetPrint(task)
      }
    }
    if (fonts.size > 512) throw new SheetPrintError('SHEET_PRINT_LIMIT', '单次打印字体组合超过512种。')
    await wait(document.fonts.ready, task)
    for (const font of fonts) { await wait(document.fonts.load(font), task); assertCurrent() }
    commentPages = await prepareSheetPrintComments(workbook, plan, task, (sheetId, range) => {
      options.assertPrintTargets?.([{ sheetId, range: { ...range } }])
      assertRead(sheetId, range)
    }, bytes => {
      budget(bytes); residentBytes += bytes
    })
    assertCurrent()
    let completed = 0
    for (const [key, resource] of media) {
      const actual = (await wait(readSheetImageResources([resource], { signal: mediaController.signal, current }), task))[0]!
      budget(actual.width * actual.height * 4)
      const decoding = decodeSheetImageSource(actual.source, mediaController.signal).then(image => {
        if (!current()) { image.src = ''; throw new SheetPrintError('SHEET_PRINT_STALE', '打印图片来源已经改变。') }
        ownedImages.add(image); return image
      })
      const image = await wait(decoding, task)
      assertCurrent()
      const bytes = image.naturalWidth * image.naturalHeight * 4; budget(bytes); residentBytes += bytes; sources.set(key, image)
      options.onProgress?.('media', ++completed, media.size); await yieldSheetPrint(task)
    }
    for (const { sheetId, shape } of shapes) {
      const model = workbook.sheets.find(sheet => sheet.id === sheetId)!, axes = plan.sheets.get(sheetId)!.geometry, projected = (model.shapes ?? []).map(shape => ({ ...shape, geometry: sheetShapeDrawingGeometry(shape, axes) }))
      const occurrence = readOfficeOleOccurrence(shape.metadata), oleFile = occurrence?.attachmentId ? readOfficeOleResource(workbook).files[occurrence.attachmentId] : undefined
      const rendered = await prepareSheetPrintShapeAsync(shape, maximum - residentBytes, { computeClientFactory: options.computeClientFactory, oleFile, signal: mediaController.signal, imageSource: resource => sources.get(resourceKey(resource)), connectors: { shapes: projected } }); shapeCanvases.add(rendered.canvas); residentBytes += rendered.bytes
      assertCurrent()
      overlays.set(sheetId, [...overlays.get(sheetId) ?? [], rendered.command]); await yieldSheetPrint(task)
    }
    for (const chart of workbook.charts ?? []) {
      if (printModes.get(chart.sheetId)?.draft || !grids.has(chart.sheetId) || !visible(chart.sheetId)('chart', chart)) continue
      const sheet = plan.sheets.get(chart.sheetId); if (!sheet) continue
      const bounds = chartDrawingWorldBounds(chart), range = { startRow: sheet.geometry.rows.locate(Math.max(0, bounds.top - GRID_HEADER_HEIGHT)),
        endRow: sheet.geometry.rows.locate(Math.max(0, bounds.top + bounds.height - GRID_HEADER_HEIGHT - 1e-7)), startCol: sheet.geometry.columns.locate(Math.max(0, bounds.left - GRID_HEADER_WIDTH)),
        endCol: sheet.geometry.columns.locate(Math.max(0, bounds.left + bounds.width - GRID_HEADER_WIDTH - 1e-7)) }
      if (!selected(chart.sheetId, range)) continue
      captureOverlay(chart.sheetId, range)
      const guard = await prepareChartReadPermissionGuard(workbook, chart, userId, { signal: mediaController.signal,
        assertCurrent: () => assertSheetPrintTask(task), memoryBudgetBytes: Math.max(1, maximum - residentBytes) })
      budget(guard.estimatedBytes)
      chartReadGuards.push(guard)
      const computed = await charts().request(workbook, chart, { documentId: workbook.id!, modelRevision: options.modelRevision ?? 0, userId,
        signal: options.signal, assertCurrent, nativeSourceTrace: guard.nativeSourceTrace,
        memoryBudgetBytes: Math.max(1, maximum - residentBytes), priority: 'interactive' }).promise
      assertCurrent()
      budget(computed.estimatedCacheBytes); residentBytes += computed.estimatedCacheBytes
      const local = { ...chart, position: { x: 0, y: 0 }, drawingGeometry: undefined }, presentation = options.chartThemes?.resolve(local),
        raw = chartRenderCommands(workbook, presentation?.chart ?? local, computed.statistics, presentation?.theme), geometry = chart.drawingGeometry,
        matrix = geometry ? { a: geometry.matrix.a * geometry.width / chart.size.width, b: geometry.matrix.b * geometry.width / chart.size.width,
          c: geometry.matrix.c * geometry.height / chart.size.height, d: geometry.matrix.d * geometry.height / chart.size.height, e: geometry.matrix.e + GRID_HEADER_WIDTH, f: geometry.matrix.f + GRID_HEADER_HEIGHT }
          : { a: 1, b: 0, c: 0, d: 1, e: chart.position.x, f: chart.position.y }
      const commands = raw.map<DrawCommand>(command => ({ ...command, matrix: multiplyDrawingAffine(matrix, command.matrix ?? { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 }),
        localClip: command.clip ?? command.localClip, clip: undefined, drawingRef: { kind: 'chart', id: chart.id } }))
      budget(commands.length * 512); residentBytes += commands.length * 512; overlays.set(chart.sheetId, [...overlays.get(chart.sheetId) ?? [], ...commands]); await yieldSheetPrint(task)
    }
    for (const slicer of workbook.slicers ?? []) {
      if (printModes.get(slicer.hostSheetId)?.draft || !grids.has(slicer.hostSheetId) || !visible(slicer.hostSheetId)(slicer.type, slicer)) continue
      const sheet = plan.sheets.get(slicer.hostSheetId); if (!sheet || !printableFrame(resolveSlicerBounds(slicer, sheet.geometry))) continue
      const frame = slicerDrawingGeometry(slicer, sheet.geometry), bounds = drawingAffineBounds(frame), range = { startRow: sheet.geometry.rows.locate(Math.max(0, bounds.top)),
        endRow: sheet.geometry.rows.locate(Math.max(0, bounds.top + bounds.height - 1e-7)), startCol: sheet.geometry.columns.locate(Math.max(0, bounds.left)), endCol: sheet.geometry.columns.locate(Math.max(0, bounds.left + bounds.width - 1e-7)) }
      if (!selected(slicer.hostSheetId, range)) continue
      const { hostSheetId, revision, cacheId } = slicer
      captureOverlay(hostSheetId, range)
      const cache = workbook.slicerCaches?.find(candidate => candidate.id === cacheId)
      const cacheRevision = cache?.revision
      const guard = () => {
        if (slicer.hostSheetId !== hostSheetId || slicer.cacheId !== cacheId || slicer.revision !== revision
          || cache && (!workbook.slicerCaches?.includes(cache) || cache.revision !== cacheRevision)
          || !workbook.slicers?.includes(slicer)) throw new SheetPrintError('SHEET_PRINT_STALE', '打印切片器已变化。')
        assertRead(hostSheetId, range)
        assertSlicerSourceReadPermission(workbook, slicer, userId)
      }
      const assertSlicerCurrent = () => { assertCurrent(); guard() }
      assertSlicerCurrent()
      const context = { unitId: workbook.id!, baseRevision: options.modelRevision ?? 0, locale: options.locale, assertCurrent: assertSlicerCurrent }, query = slicers(),
        metadata = await query.getSourceMetadata(workbook, slicer, context, options.signal),
        initialViewport = slicerMemberViewport(slicer, frame.width, frame.height), items: SlicerDisplayMember[] = []
      let total = 0
      let viewport = initialViewport
      if (slicer.type === 'slicer') {
        const first = await query.getDisplayMemberWindow(workbook, slicer, { start: initialViewport.start, count: Math.min(200, initialViewport.count), signal: options.signal }, context)
        total = first.total; viewport = slicerMemberViewport(slicer, frame.width, frame.height, total)
        if (viewport.start === initialViewport.start) items.push(...first.items)
        for (let offset = items.length; offset < Math.min(viewport.count, total - viewport.start); offset += 200) {
          const count = Math.min(200, viewport.count - offset, total - viewport.start - offset),
            window = await query.getDisplayMemberWindow(workbook, slicer, { start: viewport.start + offset, count, signal: options.signal }, context)
          items.push(...window.items); if (window.items.length < count) break
        }
      }
      assertSlicerCurrent()
      const guards = slicerGuards.get(hostSheetId) ?? []
      guards.push(guard); slicerGuards.set(hostSheetId, guards)
      const control: SlicerCanvasControl = { model: slicer, items: [], styleOwner: workbook, timeline: metadata.timeline,
        memberWindow: { start: viewport.start, total, items }, dataStatus: { pending: false, total, metadata } },
        commands = slicerObjectDrawCommands(slicerObjectLayouts(sheet.geometry, [control], workbook.date1904 ?? false, options.locale))
      budget(commands.length * 512); residentBytes += commands.length * 512
      overlays.set(slicer.hostSheetId, [...overlays.get(slicer.hostSheetId) ?? [], ...commands]); await yieldSheetPrint(task)
    }
    for (const page of plan.pages) {
      const model = page.render.watermark === undefined ? workbook.watermark : page.render.watermark
      if (!model) continue
      let tile = tiles.get(model)
      if (!tile) {
        const prepared = await prepareSheetWatermarkRasterTile(model, { ...options, signal: options.signal, current, user, maxWorkingBytes: Math.max(1, maximum - residentBytes) })
        tile = prepared.tile
        const bytes = tile.canvas.width * tile.canvas.height * 4
        try { budget(bytes) } catch (error) { tile.canvas.width = tile.canvas.height = 1; throw error }
        residentBytes += bytes; tiles.set(model, tile)
      }
      pageTiles.set(page.id, tile)
    }
    // Appendix authors can lie outside every grid target. Recheck the actual
    // owners after asynchronous loading, without expanding grid media queries.
    const authorizeComments = (items: NonNullable<ReturnType<SheetPrintCommentPages['get']>>) => {
      options.assertPrintTargets?.(items.map(item => ({ sheetId: item.sheetId, range: { ...item.range } })))
      for (const item of items) assertRead(item.sheetId, item.range)
      assertCurrent()
    }
    assertGridTargets(plan.targets); assertCurrent()
    for (const items of commentPages.values()) authorizeComments(items)
    for (const sheetId of new Set([...slicerGuards.keys(), ...overlayRanges.keys()])) assertOverlays(sheetId)
    return { workbook, plan, now, assertGrid, assertOverlays,
      printMode: id => printModes.get(id),
      reservePrintPixels(bytes) {
        assertCurrent(); budget(bytes + conditionalReserved); residentBytes += bytes
        return () => { residentBytes -= bytes }
      },
      get estimatedWorkingBytes() { return residentBytes + conditionalReserved }, locale: options.locale, imageSource: resource => {
      const source = sources.get(resourceKey(resource))
      if (!source && media.has(resourceKey(resource))) throw new SheetPrintError('SHEET_PRINT_MEDIA', '打印所需图片尚未准备完成。')
      return source
    }, checkboxState: createSheetPrintCheckboxReader(workbook, (sheetId, range) => { assertRead(sheetId, range); return true }),
      canViewCell: (sheetId, row, col) => canRead(sheetId, [{ startRow: row, endRow: row, startCol: col, endCol: col }]),
      canReadSource: (sheetId, range, unitId) => {
        const source = (unitId === undefined || unitId === workbook.id ? sparklineContext.sheets
          : sparklineContext.externalWorkbooks?.find(book => book.unitId === unitId)?.sheets)?.find(sheet => sheet.id === sheetId)
        return !!source && canReadSparkline(source, range, unitId)
      }, sparklineContext, sparklineSamples, conditionalStatistics, nativeHeaders, nativeErrorText,
      commentCommands: page => {
        assertCurrent()
        const items = commentPages?.get(page.id)
        if (!items?.length) return []
        if (items.some(item => item.sheetId !== page.sheetId)) throw new SheetPrintError('SHEET_PRINT_STALE', '批注页不属于当前工作表。')
        authorizeComments(items)
        return items.flatMap(item => item.commands)
      },
      prepareConditionalPage: (page: SheetPrintPage): Promise<ConditionalFormatFormulaReader> => {
        const run = conditionalQueue.then(async () => {
          assertCurrent()
          const sheet = plan.sheets.get(page.sheetId), rules = sheet?.sheet.conditionalFormats ?? []
          if (page.fragments.length) assertGrid(page)
          if (!sheet || !page.fragments.length || !rules.some(rule => conditionalRuleExpressions(rule).length)) return () => undefined
          if (conditionalSheet !== page.sheetId || !conditionalExpressions) {
            conditionalExpressions?.dispose()
            conditionalSheet = page.sheetId
            const available = Math.floor((maximum - residentBytes) * 0.6)
            conditionalReserved = available
            conditionalExpressions = new ConditionalFormatExpressions(workbook, page.sheetId, rules, {
              workerFactory: options.formulaWorkerFactory,
              documentId: workbook.id ?? page.sheetId, modelRevision: options.modelRevision ?? 0, userId, region: options.locale,
              signal: mediaController.signal, assertCurrent, customFunctions: sparklineContext.customFunctions,
              memoryBudgetBytes: available, retainedBytes: Math.min(16 * 1024 * 1024, Math.floor(available / 8)),
              canViewCell: (row, column) => {
                const merge = sheet.geometry.mergeAt(row, column)
                return canRead(page.sheetId, [merge ? { startRow: merge.startRow, endRow: merge.endRow, startCol: merge.startColumn, endCol: merge.endColumn }
                  : { startRow: row, endRow: row, startCol: column, endCol: column }])
              },
            })
          }
          const areas = sheetPrintConditionalAreas({ plan }, page)
          await conditionalExpressions.prepare(areas); assertCurrent()
          // The page owns its small result snapshot; a later page may evict the cache.
          return conditionalExpressions.snapshot(areas)
        })
        conditionalQueue = run.then(() => {}, () => {})
        return run
      }, overlayCommands: overlays,
      watermark: (page: SheetPrintPage) => pageTiles.get(page.id), dispose }
  } catch (error) { dispose(); throw error }
}
