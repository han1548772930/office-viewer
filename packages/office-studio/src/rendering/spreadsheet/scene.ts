import type { SheetCellImageHit } from './cell-image-hit.ts'
import type { ExcelCellView } from '../../services/excelViewAdapter'
import { sheetViewCellAt } from '../../services/excelViewAdapter.ts'
import type { DrawCommand, RenderRect, RenderScene, RetainedSceneBackground } from '../contracts'
import { intersectRect } from '../geometry.ts'
import { interactionTint } from '../interaction-colors.ts'
import { createSpreadsheetInteractionTheme, sheetThemeGridlineColor, SHEET_DEFAULT_TEXT_COLOR, SHEET_HEADER_FONT, type SpreadsheetInteractionTheme } from './interaction-theme.ts'
import { sheetGridlinePaint } from './gridline-paint.ts'
import { cellAddress, columnLabel, GRID_HEADER_HEIGHT, GRID_HEADER_WIDTH, gridViewportHeaders, parseAddress, SpreadsheetGeometry } from './layout.ts'
import type { GridRange, GridViewport } from './layout'
import { presentSheetCellNumber, sheetCellStoredValueType } from '../../features/sheet-workbench/sheet-number-presentation.ts'
import { sheetCellTextAlignment } from '../../features/sheet-workbench/sheet-cell-alignment.ts'
import { canSheetCellTextOverflow } from '../../features/sheet-workbench/sheet-cell-text-layout.ts'
import { createSheetCellTextCommands, type SheetCellTextHyperlinkHit } from './cell-text.ts'
import { createSheetCellBodyCommands } from './cell-body.ts'
import { isSheetCellImageVisible, sheetCellBodyContent } from '../../features/sheet-images/sheet-cell-body-content.ts'
import { createSheetBorderLines as createBorderLines } from './borders.ts'
import { sparklineCommandsForCell, type SparklineRenderContext } from '../../features/sparkline/sparkline-render.ts'
import { createConditionalFormatStyleResolver, type ConditionalFormatScopeReader } from '../../features/conditional-formatting/conditional-formatting.ts'
import { SHEET_FILTER_ICON_SIZE } from '../../features/sheet-sort-filter/sheet-filter-header.ts'
import { conditionalIconPreset } from '../../features/conditional-formatting/conditional-icon-presets.ts'
import { createFormulaExpressionSession, type FormulaRecalculationSession } from '../../features/formula/formula-engine.ts'
import { FormulaIterationPending } from '../../features/formula/formula-iteration.ts'
import { conditionalFormatFormulaAt } from '../../features/conditional-formatting/conditional-format-formulas.ts'
import type { ConditionalFormatFormulaReader } from '../../features/conditional-formatting/conditional-format-expressions.ts'
import { sheetFormulaHostPolicy } from '../../features/sheet-workbench/sheet-formula-policy.ts'
import { createBlankSheet, defaultCellStyle, type SpreadsheetCell, type WorkbookModel } from '../../domain/model.ts'
import { resolveActiveSelectionIndex, sheetCopyOutlineCommands, sheetRangeDashedOutlineCommands, sheetSelectionOutlineCommand, SHEET_GUIDE_STROKE_WIDTH, SHEET_SELECTION_HANDLE_SIZE } from './selection.ts'
import { crosshairHighlightRanges } from '../../features/sheet-crosshair/crosshair-highlight.ts'
import { sheetMergedBorderSegments } from '../../features/sheet-workbench/sheet-cell-border.ts'
import type { CellRange } from '../../domain/model.ts'
import type { SheetImageResource } from '../../domain/sheet-images.ts'
import type { SheetDrawingLeafRef } from '../../domain/sheet-drawings.ts'
import { orderSheetDrawingCommands } from './drawing-order.ts'
import type { OfficePresenceMember } from '../../features/collaboration/office-presence-value'
import { appendSheetPresence } from './presence'
import { effectiveFormulaImage, formulaImageCellId, formulaImageRenderLabel, readFormulaPresentation } from '../../features/formula/formula-presentation.ts'
import type { SheetImageRenderStatus } from '../../features/sheet-images/sheet-image-render-cache.ts'
import { formulaCellImageRect, formulaImageIntrinsicSize } from '../../features/formula/formula-image-layout.ts'
import { createSheetValidationTagCommands, type SheetValidationTagTheme } from './validation-cell-tags.ts'
import { createSheetValidationInvalidMarker } from './validation-cell-markers.ts'
import { sheetCheckboxRect } from './validation-checkbox-layout.ts'
import { sheetValidationCellArrowSpace, sheetValidationListRuleAt, sheetValidationSingleOptionColor,
  type SheetValidationTagOptionsAt } from '../../features/sheet-validation/validation-tag-layout.ts'

function gradientDataBarColor(color: string, strength: number): string {
  const channels = color.match(/^#([\da-f]{2})([\da-f]{2})([\da-f]{2})$/i)
  if (!channels) return color
  return `#${channels.slice(1).map(channel => Math.round(255 + (parseInt(channel, 16) - 255) * (0.2 + 0.8 * strength)).toString(16).padStart(2, '0')).join('')}`
}

export interface SheetNumberFormatPreview { pattern: string; ranges: readonly GridRange[] }
export type { SpreadsheetInteractionTheme } from './interaction-theme.ts'

export function sheetNumberFormatPreviewPatternAt(preview: SheetNumberFormatPreview | undefined, row: number, column: number): string | undefined {
  return preview?.ranges.some(range => row >= range.startRow && row <= range.endRow && column >= range.startColumn && column <= range.endColumn)
    ? preview.pattern : undefined
}

export interface SpreadsheetSceneOptions {
  /** Canvas-owned presentation reader; detached renders resolve directly. */
  cellAt?: (row: number, column: number) => ExcelCellView
  /** Visible editor controls reserve logical CSS pixels; detached output has no controls. */
  cellControlInsets?: (row: number, column: number) => { left: number; right: number; align?: 'left' | 'right' } | undefined
  suppressFreezeGuides?: boolean
  chartPageTheme?: { canvas: string; paper: string; border: string }
  /** Host appearance only; author cell colors and printed content are separate. */
  interactionTheme?: Partial<SpreadsheetInteractionTheme>
  hoveredOutlineId?: string
  /** Page-only error replacement. An empty string intentionally prints a blank. */
  printing?: boolean
  printDraft?: boolean
  printBlackAndWhite?: boolean
  printErrorText?: string
  /** Default when the worksheet has no custom color (e.g. printing). */
  gridlinesColor?: string
  sparklineContext?: SparklineRenderContext
  conditionalFormatScopes?: ConditionalFormatScopeReader
  conditionalFormatFormulas?: ConditionalFormatFormulaReader
  region?: string
  activeCell: string
  editing?: boolean
  selectedCells: readonly string[]
  selectedRanges?: readonly GridRange[]
  activeRangeIndex?: number
  /** Helper outline shown while the fill handle is being dragged. */
  fillPreviewRange?: GridRange
  /** Format-painter source is a transient view mark, rendered only by its owning worksheet. */
  formatPainterSource?: GridRange
  formatPainterColor?: string
  /** Rule ranges are a transient preview; selection and authored styles remain unchanged. */
  conditionalFormatPreviewRanges?: readonly GridRange[]
  protectionPreviewRanges?: readonly GridRange[]
  /** Display only. Does not participate in selection, crosshair or handle hit testing. */
  arrayFormulaRange?: GridRange
  conditionalFormatPreviewColor?: string
  suppressFillHandle?: boolean
  searchMatchAt?: (key: string) => boolean
  /** Temporary presentation for selected numeric cells; it is excluded from document history. */
  numberFormatPreview?: SheetNumberFormatPreview
  /** Drawing-object commands are expressed in unscaled worksheet CSS pixels. */
  overlayCommands?: readonly DrawCommand[]
  remotePresence?: readonly OfficePresenceMember[]
  canViewPresenceRange?: (range: CellRange) => boolean
  imageSource?: (resource: SheetImageResource) => CanvasImageSource | undefined
  imageStatus?: (resource: SheetImageResource) => SheetImageRenderStatus | undefined
  imageVisible?: (row: number, column: number) => boolean
  backgroundImageSource?: CanvasImageSource
  backgroundImageVersion?: number
  /** Screen-fixed transparent watermark, shared by Canvas2D and WebGPU. */
  watermarkImageSource?: CanvasImageSource
  watermarkImageVersion?: number
  imageCommands?: readonly DrawCommand[]
  drawingOrder?: readonly SheetDrawingLeafRef[]
  crosshairHighlight?: { enabled: boolean; color: string }
  /** Defined (including empty) while formula-reference selection owns the guides. */
  formulaReferenceRanges?: readonly GridRange[]
  formulaReferenceColor?: string
  validationTagTheme?: SheetValidationTagTheme
  /** Formatted candidates arrive from a permission/owner-aware feature reader; rendering does not evaluate list formulas. */
  validationTagOptions?: SheetValidationTagOptionsAt
  /** Replaceable checkbox controls are owned by the Ant overlay, while cell backgrounds/borders stay on Canvas. */
  checkboxRenderable?: (row: number, column: number) => boolean
  /** Static output only; editor widgets continue to be supplied by Ant Checkbox. */
  checkboxStaticState?: (row: number, column: number) => { checked: boolean } | undefined
  validationInvalid?: (row: number, column: number) => boolean
  validationInvalidColor?: string
  cellNoteAt?: (row: number, column: number) => boolean
  cellNoteColor?: string
  cellThreadStateAt?: (row: number, column: number) => 'active' | 'resolved' | undefined
  cellThreadColor?: string
  cellThreadResolvedColor?: string
  canViewCell?: (row: number, column: number) => boolean
}
export function displayCell(cell: ExcelCellView | undefined, date1904 = false, region?: string, previewPattern?: string): string {
  return presentSheetCellNumber(cell, date1904, region, previewPattern).text
}

export type SpreadsheetScene = RenderScene & { hyperlinkHits: Array<SheetCellTextHyperlinkHit & { key: string }> }
export type SpreadsheetDrawingSceneOptions = Pick<SpreadsheetSceneOptions, 'overlayCommands' | 'imageCommands' | 'drawingOrder'>
export type SpreadsheetSceneLayers = SpreadsheetScene & { drawingOffset: number; cellBackground: RetainedSceneBackground }
type SpreadsheetCellPaintOptions = Pick<SpreadsheetSceneOptions, 'cellAt' | 'cellControlInsets' | 'interactionTheme' | 'gridlinesColor' | 'sparklineContext' | 'region'
  | 'searchMatchAt' | 'printing' | 'printDraft' | 'printBlackAndWhite' | 'printErrorText' | 'numberFormatPreview' | 'imageSource' | 'imageStatus' | 'imageVisible' | 'backgroundImageSource'
  | 'backgroundImageVersion' | 'validationTagTheme' | 'validationTagOptions' | 'checkboxRenderable' | 'checkboxStaticState'
  | 'validationInvalid' | 'validationInvalidColor' | 'cellNoteAt' | 'cellNoteColor' | 'cellThreadStateAt' | 'cellThreadColor'
  | 'cellThreadResolvedColor' | 'canViewCell' | 'conditionalFormatScopes' | 'conditionalFormatFormulas'>
type SelectionTint = { index: number; key: string; row: number; column: number; rect: RenderRect; clip: RenderRect }
type SheetPane = ReturnType<SpreadsheetGeometry['panes']>[number]

/** Layout and hit-testing share the same sparse axes and frozen-pane transforms. */
export function createSpreadsheetScene(geometry: SpreadsheetGeometry, viewport: GridViewport,
  options: SpreadsheetSceneOptions): SpreadsheetScene {
  return composeSpreadsheetScene(createSpreadsheetSceneLayers(geometry, viewport, options), geometry, viewport, options)
}

/** Selection changes reuse the exact cell paint order, including why a tint
 * belongs below text, search highlights and authored borders. */
export function createSpreadsheetCellPaint(geometry: SpreadsheetGeometry, viewport: GridViewport, options: SpreadsheetCellPaintOptions) {
  const cellAt = options.cellAt ?? ((row: number, column: number) => sheetViewCellAt(geometry.sheet, row, column))
  const headerWidth = geometry.headerWidth, headerHeight = geometry.headerHeight
  const interaction = createSpreadsheetInteractionTheme(options.interactionTheme)
  const draft = options.printing && options.printDraft
  const plainPaper = draft || options.printing && options.printBlackAndWhite
  const gridlineColor = draft || geometry.sheet.showGridlines === false ? undefined
    : sheetGridlinePaint(geometry.sheet.gridlinesColor ?? options.gridlinesColor ?? sheetThemeGridlineColor(interaction.headerBorder, interaction.headerText))
  viewport = { ...viewport, headerWidth, headerHeight }
  const sparklineContext: SparklineRenderContext = { ...options.sparklineContext,
    groupCache: new Map(), sampleCache: new Map(), sourceReadCache: new Map(), frameGroups: new Map() }
  const commands: DrawCommand[] = options.backgroundImageSource ? [{ kind: 'image', x: 0, y: 0, width: viewport.width, height: viewport.height,
    source: options.backgroundImageSource, sourceVersion: options.backgroundImageVersion }] : []
  const cellImageHits = new Map<string, SheetCellImageHit[]>()
  function addImageHit(key: string, hit: SheetCellImageHit) {
    if (hit.clip.width <= 0 || hit.clip.height <= 0 || hit.width <= 0 || hit.height <= 0) return
    const current = cellImageHits.get(key)
    if (current) current.push(hit)
    else cellImageHits.set(key, [hit])
  }
  const hyperlinkHits: Array<SheetCellTextHyperlinkHit & { key: string }> = []
  const tintPositions: Array<SelectionTint | { index: number; pane: SheetPane }> = []
  const tableFilterHeaders = new Set((geometry.sheet.tableFilterHeaders ?? []).flatMap(header => header.columns.map(column => `${header.row}:${column}`)))
  const panes = geometry.panes(viewport), z = viewport.zoom
  const conditionalRules = geometry.sheet.conditionalFormats ?? []
  const conditionalStyleAt = createConditionalFormatStyleResolver(conditionalRules, function* () {
    for (const address in geometry.sheet.cells) {
      if (!Object.hasOwn(geometry.sheet.cells, address)) continue
      const position = parseAddress(address)
      if (position && (!options.canViewCell || options.canViewCell(position.row, position.column))) {
        yield { row: position.row, column: position.column, value: geometry.sheet.cells[address]!.rawValue }
      }
    }
  }, options.conditionalFormatScopes)
  let formulaSession: FormulaRecalculationSession | undefined
  const createFormulaWorkbook = (): WorkbookModel => {
    const formulaSheet = createBlankSheet(geometry.sheet.name)
    formulaSheet.id = geometry.sheet.id
    formulaSheet.cells = Object.fromEntries(Object.entries(geometry.sheet.cells).flatMap(([address, cell]) => {
      const position = parseAddress(address)
      if (!position || options.canViewCell && !options.canViewCell(position.row, position.column)) return []
      const style = defaultCellStyle()
      style.font.bold = cell.bold ?? false
      style.font.italic = cell.italic ?? false
      style.font.color = cell.hyperlink ? '#0563c1' : cell.color ?? SHEET_DEFAULT_TEXT_COLOR
      style.fill = cell.background ?? '#ffffff'
      const modelCell: SpreadsheetCell = {
        id: `${position.row}:${position.column}`, row: position.row, col: position.column,
        value: cell.rawValue ?? cell.value, formula: cell.formula ? (cell.formula.startsWith('=') ? cell.formula : `=${cell.formula}`) : null,
        display: cell.displayValue ?? cell.value, style, hyperlink: cell.hyperlink,
      }
      return [[`${position.row}:${position.column}`, modelCell]]
    }))
    return { kind: 'workbook', name: geometry.sheet.name, sheets: [formulaSheet], activeSheetId: formulaSheet.id,
      date1904: geometry.sheet.date1904 ?? false, modified: false, pivotTables: [] }
  }
  const paintCell = (row: number, column: number, clip: RenderRect, foreground: DrawCommand[], borders: DrawCommand[], visibleRange: CellRange, foregroundOnly = false) => {
    const key = cellAddress(row, column), controlInsets = options.cellControlInsets?.(row, column), originalCell = cellAt(row, column)
    const cell = controlInsets?.align ? { ...originalCell, align: controlInsets.align } : originalCell
    const rect = geometry.cellRect(row, column, viewport)
    const merge = geometry.mergeAt(row, column)
    // A merged owner can contribute to several frozen panes. Paint its full
    // frame in the receiving pane, then clip, just like its selection outline.
    if (merge) {
      if (merge.startRow < geometry.frozenRows && visibleRange.startRow >= geometry.frozenRows) rect.y -= viewport.scrollTop
      if (merge.startColumn < geometry.frozenColumns && visibleRange.startCol >= geometry.frozenColumns) rect.x -= viewport.scrollLeft
    }
    const visible = intersectRect(rect, clip)
    if (rect.width <= 0 || rect.height <= 0 || !foregroundOnly && (visible.width <= 0 || visible.height <= 0)) return
    const canView = options.canViewCell?.(row, column) !== false
    const pattern = canView && !plainPaper ? cell?.patternFill : undefined
    if (!foregroundOnly) commands.push({ kind: 'rect', ...rect, fill: plainPaper ? '#ffffff' : pattern ? pattern.background ?? '#ffffff'
      : cell?.background ?? (geometry.sheet.backgroundImage ? 'transparent' : '#ffffff'), clip,
      ...(pattern ? { pattern: { name: pattern.pattern, color: pattern.foreground ?? '#000000', unit: Math.max(1, z) } } : {}) })
    if (!canView) {
      if (gridlineColor && !foregroundOnly) commands.push({ kind: 'rect', ...rect, fill: 'transparent', stroke: gridlineColor, strokeWidth: 1, physicalPixelWidth: true, pixelSnap: true, clip })
      return
    }
    const validationRule = sheetValidationListRuleAt(geometry.sheet.dataValidations, row, column)
    const validationOptions = validationRule && options.validationTagOptions?.(row, column)
    const validationFill = sheetValidationSingleOptionColor(validationRule, cell, validationOptions)
    if (!plainPaper && validationFill && !foregroundOnly) commands.push({ kind: 'rect', ...rect, fill: validationFill, clip })
    const conditionalFormulaValue = (formula: string, rule: NonNullable<typeof geometry.sheet.conditionalFormats>[number]) => {
        const numeric = formula.trim().replace(/^=/, '')
        if (/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[Ee][+-]?\d+)?$/.test(numeric)) return Number(numeric)
        if (options.conditionalFormatFormulas) return options.conditionalFormatFormulas(formula, rule, row, column)
        try {
          const translated = conditionalFormatFormulaAt(formula, rule, row, column)
          if (translated === undefined) return undefined
          // All cells in this paint share one expression session. Rebuilding
          // a complete dependency graph for every visible cell is unnecessary
          // for detached conditions and makes even a small viewport expensive.
          formulaSession ??= createFormulaExpressionSession(options.sparklineContext?.formulaWorkbook ?? createFormulaWorkbook(), {
            ...sheetFormulaHostPolicy(options.sparklineContext?.userId ?? 'local-user'), numberFormatLocale: options.region,
          })
          while (true) {
            try {
              const result = formulaSession.evaluateExpression(translated.startsWith('=') ? translated : `=${translated}`,
                geometry.sheet.id, { row, column }, `conditional/${rule.id}/${row}/${column}/${formula}`, true)
              return result !== null && typeof result === 'object' && result.kind === 'array' ? result.values[0] : result
            } catch (error) { if (!(error instanceof FormulaIterationPending)) throw error }
          }
        } catch { return undefined }
      }
    const conditionalStyle = conditionalStyleAt(row, column, cell?.rawValue,
      (formula, rule) => { const result = conditionalFormulaValue(formula, rule); return result === true || typeof result === 'number' && result !== 0 }, conditionalFormulaValue)
    if (!plainPaper && conditionalStyle.fill && !foregroundOnly) commands.push({ kind: 'rect', ...rect, fill: conditionalStyle.fill, clip })
    if (!draft && conditionalStyle.dataBar && !foregroundOnly) {
      const bar = conditionalStyle.dataBar
      const width = rect.width * bar.fraction
      const x = rect.x + rect.width * bar.start - (bar.negative ? width : 0)
      if (bar.gradient) {
        const segments = Math.max(1, Math.min(32, Math.ceil(width / 4)))
        for (let index = 0; index < segments; index++) {
          const fraction = (index + 0.5) / segments
          const color = gradientDataBarColor(bar.color, bar.negative ? fraction : 1 - fraction)
          commands.push({ kind: 'rect', x: x + width * index / segments, y: rect.y + rect.height * 0.18, width: width / segments, height: rect.height * 0.64, fill: color, clip })
        }
      } else commands.push({ kind: 'rect', x, y: rect.y + rect.height * 0.18, width, height: rect.height * 0.64, fill: bar.color, clip })
    }
    const conditionalIcon = !draft && conditionalStyle.icon ? conditionalIconPreset(conditionalStyle.icon.iconType, conditionalStyle.icon.iconId) : undefined
    if (gridlineColor && !foregroundOnly) commands.push({ kind: 'rect', ...rect, fill: 'transparent', stroke: gridlineColor, strokeWidth: 1, physicalPixelWidth: true, pixelSnap: true, clip })
    const authoredBody = sheetCellBodyContent(cell)
    const picture = effectiveFormulaImage(cell, formulaImageCellId(geometry.sheet.id, row, column))
    const effectiveImage = isSheetCellImageVisible(picture) ? picture : undefined
    const decodedImage = !draft && !authoredBody && effectiveImage && (!options.imageVisible || options.imageVisible(row, column)) && options.imageSource?.(effectiveImage.resource)
    const imagePresentation = readFormulaPresentation(cell) ?? readFormulaPresentation(effectiveImage)
    if (decodedImage && effectiveImage && !foregroundOnly) {
      const bounds = formulaCellImageRect(rect, formulaImageIntrinsicSize(decodedImage, effectiveImage.resource),
        imagePresentation?.kind === 'image' ? imagePresentation : undefined, z), imageClip = intersectRect(rect, clip)
      foreground.push({ kind: 'image', ...bounds, source: decodedImage, clip: imageClip })
      if (!cell?.formula && cell?.image) addImageHit(key, { ...bounds, clip: imageClip, id: cell.image.id, resource: cell.image.resource })
    }
    if (!foregroundOnly) tintPositions.push({ index: commands.length, key, row, column, rect, clip })
    if ((cell?.border || merge) && !foregroundOnly) {
      const segments = merge ? sheetMergedBorderSegments({ startRow: merge.startRow, endRow: merge.endRow, startCol: merge.startColumn, endCol: merge.endColumn },
        (segmentRow, segmentCol) => cellAt(segmentRow, segmentCol).border, visibleRange)
        : (['top', 'bottom', 'left', 'right'] as const).map(side => ({ side, row, col: column, edge: cell?.border?.[side] }))
      for (const segment of segments) {
        const { side } = segment, edge = borderEdge(segment.edge)
        if (!edge) continue
        const edgeRect = merge ? geometry.cellRect(segment.row, segment.col, viewport, false) : rect
        const horizontal = side === 'top' || side === 'bottom'
        const borderX = side === 'right' ? edgeRect.x + edgeRect.width : edgeRect.x
        const borderY = side === 'bottom' ? edgeRect.y + edgeRect.height : edgeRect.y
        borders.push(...createBorderLines(borderX, borderY, horizontal ? edgeRect.x + edgeRect.width : borderX,
          horizontal ? borderY : edgeRect.y + edgeRect.height, edge.style, edge.color, z, clip))
      }
      const diagonalDown = borderEdge(cell?.border?.diagonalDown ?? cell?.border?.diagonal)
      if (diagonalDown) borders.push(...createBorderLines(rect.x, rect.y, rect.x + rect.width, rect.y + rect.height, diagonalDown.style, diagonalDown.color, z, clip))
      const diagonalUp = borderEdge(cell?.border?.diagonalUp)
      if (diagonalUp) borders.push(...createBorderLines(rect.x, rect.y + rect.height, rect.x + rect.width, rect.y, diagonalUp.style, diagonalUp.color, z, clip))
      for (const [key, x1, y1, x2, y2] of compoundDiagonalSegments) {
        const edge = borderEdge(cell?.border?.[key])
        if (edge) borders.push(...createBorderLines(rect.x + x1 * rect.width, rect.y + y1 * rect.height,
          rect.x + x2 * rect.width, rect.y + y2 * rect.height, edge.style, edge.color, z, clip))
      }
    }
    // Apply only after permissions and conditional formatting have read the real value.
    const printError = options.printErrorText !== undefined && (sheetCellStoredValueType(cell) === 'error'
      || !!cell?.formula && !cell.cachedDataType && typeof cell.metadata?.formulaError === 'string')
    const presentation = printError ? { text: options.printErrorText!, runs: undefined } : presentSheetCellNumber(cell, geometry.sheet.date1904, options.region,
      sheetNumberFormatPreviewPatternAt(options.numberFormatPreview, row, column))
    const hideValue = Boolean(conditionalStyle.dataBar && !conditionalStyle.dataBar.showValue || conditionalStyle.icon && !conditionalStyle.icon.showValue)
    const text = hideValue ? '' : printError ? presentation.text : imagePresentation?.kind === 'image' && effectiveImage
      ? draft || decodedImage ? '' : formulaImageRenderLabel(options.imageStatus?.(effectiveImage.resource)) : presentation.text
    const filter = geometry.sheet.autoFilter
    const filterSpace = tableFilterHeaders.has(`${row}:${column}`) ? 19 * z
      : filter && row === filter.range.startRow && column >= filter.range.startCol && column <= filter.range.endCol ? SHEET_FILTER_ICON_SIZE * z : 0
    const leftInset = Math.min(rect.width, Math.max(0, controlInsets?.left ?? 0) * z)
    const rightInset = Math.min(rect.width - leftInset, Math.max(filterSpace, Math.max(0, controlInsets?.right ?? 0) * z))
    const contentRect = leftInset || rightInset ? { ...rect, x: rect.x + leftInset, width: rect.width - leftInset - rightInset } : rect
    if (conditionalIcon?.tiles && !foregroundOnly) {
      const iconClip = intersectRect(contentRect, clip)
      conditionalIcon.tiles.forEach((filled, index) => foreground.push({ kind: 'rect',
        x: contentRect.x + (3 + index % 2 * 8) * z, y: contentRect.y + contentRect.height / 2 + (index < 2 ? 1 : -7) * z,
        width: 6 * z, height: 6 * z, fill: filled ? conditionalIcon.color : 'transparent',
        stroke: conditionalIcon.color, strokeWidth: z, pixelSnap: true, clip: iconClip }))
    } else if (conditionalIcon && !foregroundOnly) foreground.push({ kind: 'text', x: contentRect.x + 10 * z, y: contentRect.y + contentRect.height / 2,
      text: conditionalIcon.symbol, font: `${16 * z}px "Segoe UI Symbol", sans-serif`, color: conditionalIcon.color,
      align: 'center', baseline: 'middle', clip: intersectRect(contentRect, clip) })
    if (!foregroundOnly && options.searchMatchAt?.(key)) commands.push({ kind: 'rect', ...rect, fill: interaction.searchFill, clip })
    const validationTags = !plainPaper && !printError && !hideValue && (!options.canViewCell || options.canViewCell(row, column))
      ? createSheetValidationTagCommands(validationRule, { ...cell, value: cell?.value ?? '', color: conditionalStyle.fontColor ?? cell?.color,
        bold: conditionalStyle.bold ?? cell?.bold, italic: conditionalStyle.italic ?? cell?.italic,
        underline: conditionalStyle.underline ?? cell?.underline, strike: conditionalStyle.strike ?? cell?.strike }, contentRect, intersectRect(clip, contentRect), z,
        options.validationTagTheme ?? { fill: '#EEEFF1', text: SHEET_DEFAULT_TEXT_COLOR }, undefined, validationOptions) : undefined
    const checkbox = printError ? undefined : options.checkboxStaticState?.(row, column)
    if (checkbox) {
      const { x, y, width: size } = sheetCheckboxRect(cell, rect, z), checkboxClip = intersectRect(rect, clip),
        color = plainPaper ? '#000000' : conditionalStyle.fontColor ?? cell?.color ?? interaction.primary,
        paper = plainPaper ? '#ffffff' : conditionalStyle.fill ?? cell?.background ?? '#ffffff'
      foreground.push({ kind: 'rect', x, y, width: size, height: size, fill: checkbox.checked ? color : 'transparent', stroke: color, strokeWidth: z, pixelSnap: true, clip: checkboxClip })
      if (checkbox.checked) foreground.push({ kind: 'line', x1: x + size * .2, y1: y + size * .5, x2: x + size * .43, y2: y + size * .73, color: paper, width: 2 * z, clip: checkboxClip },
        { kind: 'line', x1: x + size * .43, y1: y + size * .73, x2: x + size * .82, y2: y + size * .25, color: paper, width: 2 * z, clip: checkboxClip })
    } else if (validationTags) foreground.push(...validationTags)
    else if (!options.checkboxRenderable?.(row, column) && !hideValue && !printError && authoredBody) {
      const arrowSpace = sheetValidationCellArrowSpace(validationRule, z)
      const bodyRect = arrowSpace ? { ...contentRect, width: Math.max(0, contentRect.width - arrowSpace) } : contentRect
      foreground.push(...(createSheetCellBodyCommands({ cell, rect: bodyRect, clip: intersectRect(clip, bodyRect), zoom: z,
        iconPadding: conditionalIcon ? 18 * z : 0, color: conditionalStyle.fontColor, underline: conditionalStyle.underline,
        strike: conditionalStyle.strike, fontOverrides: { bold: conditionalStyle.bold, italic: conditionalStyle.italic },
        imageSource: options.imageSource, imagesVisible: !draft && (!options.imageVisible || options.imageVisible(row, column)),
        imageHit: hit => addImageHit(key, hit),
        imageLabel: resource => formulaImageRenderLabel(options.imageStatus?.(resource)),
        hyperlinkHit: hit => hyperlinkHits.push({ ...hit, key }) }) ?? []))
    }
    else if (!options.checkboxRenderable?.(row, column) && (text || !hideValue && presentation.runs?.some(run => run.kind === 'fill' && run.character.trim()))) {
      const align = sheetCellTextAlignment(cell)
      const iconPadding = conditionalIcon ? 18 * z : 0
      const arrowSpace = sheetValidationCellArrowSpace(validationRule, z)
      const textRect = arrowSpace ? { ...contentRect, width: Math.max(0, contentRect.width - arrowSpace) } : contentRect
      let start = textRect.x + 3 * z + iconPadding, end = textRect.x + textRect.width - 3 * z
      if (!validationRule && !leftInset && !rightInset && canSheetCellTextOverflow(cell) && !merge) {
        const bounds = geometry.overflowColumnBounds(row, column)
        if (align !== 'left') start = geometry.cellRect(row, bounds.startColumn, viewport, false).x + 3 * z + iconPadding
        if (align !== 'right') {
          const last = geometry.cellRect(row, bounds.endColumn, viewport, false)
          end = last.x + last.width - 3 * z
        }
      }
      const textClip = intersectRect(clip, { x: start, y: rect.y + z, width: Math.max(0, end - start), height: Math.max(0, rect.height - 2 * z) })
      foreground.push(...createSheetCellTextCommands({ printing: options.printing, cell, presentation: { ...presentation, text }, rect: textRect, clip: textClip, zoom: z, iconPadding,
        color: conditionalStyle.fontColor, underline: conditionalStyle.underline, strike: conditionalStyle.strike,
        hyperlinkHit: cell?.richText?.length ? hit => hyperlinkHits.push({ ...hit, key }) : undefined,
        fontOverrides: { bold: conditionalStyle.bold, italic: conditionalStyle.italic } }))
    }
    if (!draft && !foregroundOnly) foreground.push(...sparklineCommandsForCell(geometry.sheet, cell, rect, sparklineContext).map(command => ({ ...command, clip: intersectRect(command.clip ?? rect, clip) })))
    const cellHasNote = options.cellNoteAt?.(row, column)
    const threadState = options.cellThreadStateAt?.(row, column)
    // Both note interceptors own the same top-right corner. A resolved
    // thread only opts back in when the caller supplies a resolved color.
    const threadMarker = threadState === 'active' ? options.cellThreadColor ?? '#FFBD37'
      : threadState === 'resolved' ? options.cellThreadResolvedColor : undefined
    const marker = cellHasNote ? options.cellNoteColor ?? '#FFBD37' : threadMarker
    if (marker) foreground.push(...createSheetValidationInvalidMarker(rect, clip, z, marker))
    if (!foregroundOnly && options.validationInvalid?.(row, column)) foreground.push(...createSheetValidationInvalidMarker(
      rect, clip, z, options.validationInvalidColor ?? '#fe4b4b', marker ? 'left' : 'right'))
  }
  for (const pane of panes) {
    if (pane.clip.width <= 0 || pane.clip.height <= 0) continue
    const anchors = new Set<string>()
    const foreground: DrawCommand[] = [], borders: DrawCommand[] = []
    const visibleRange = { startRow: pane.rows[0] ?? 0, endRow: pane.rows.at(-1) ?? -1,
      startCol: pane.columns[0] ?? 0, endCol: pane.columns.at(-1) ?? -1 }
    for (const row of pane.rows) for (const column of pane.columns) {
      const merge = geometry.mergeAt(row, column)
      if (merge) anchors.add(cellAddress(merge.startRow, merge.startColumn))
      else paintCell(row, column, pane.clip, foreground, borders, visibleRange)
    }
    for (const address of anchors) { const cell = parseAddress(address)!; paintCell(cell.row, cell.column, pane.clip, foreground, borders, visibleRange) }
    const firstColumn = pane.columns[0], lastColumn = pane.columns.at(-1)
    if (firstColumn !== undefined && lastColumn !== undefined) {
      for (const row of pane.rows) {
        for (const column of [geometry.contentColumnBefore(row, firstColumn), geometry.contentColumnAfter(row, lastColumn)]) {
          if (column === undefined || column < geometry.frozenFirstColumn || (column < geometry.frozenColumns) !== (firstColumn < geometry.frozenColumns)
            || geometry.mergeAt(row, column) || sheetValidationListRuleAt(geometry.sheet.dataValidations, row, column)
            || !canSheetCellTextOverflow(geometry.sheet.cells[cellAddress(row, column)])) continue
          paintCell(row, column, pane.clip, foreground, borders, visibleRange, true)
        }
      }
    }
    tintPositions.push({ index: commands.length, pane })
    commands.push(...borders, ...foreground)
  }
  return { background: { commands }, hyperlinkHits, cellImageHits, panes, tintPositions }
}

/** Order and clip selection feedback independently of cell content and formatting. */
export function createSpreadsheetSceneLayers(geometry: SpreadsheetGeometry, viewport: GridViewport,
  options: Omit<SpreadsheetSceneOptions, keyof SpreadsheetDrawingSceneOptions>,
  cellPaint?: ReturnType<typeof createSpreadsheetCellPaint>): SpreadsheetSceneLayers {
  const headerWidth = geometry.headerWidth, headerHeight = geometry.headerHeight, z = viewport.zoom
  const interaction = createSpreadsheetInteractionTheme(options.interactionTheme)
  if (geometry.page) {
    const colors = options.chartPageTheme ?? { canvas: interaction.headerBackground, paper: '#ffffff', border: interaction.headerBorder }
    const commands: DrawCommand[] = [{ kind: 'rect', x: headerWidth - viewport.scrollLeft, y: headerHeight - viewport.scrollTop,
      width: geometry.page.width * z, height: geometry.page.height * z, fill: colors.paper, stroke: colors.border, strokeWidth: 1, pixelSnap: true }]
    const cellBackground = { commands: [...commands] }, drawingOffset = commands.length
    if (options.watermarkImageSource) commands.push({ kind: 'image', x: 0, y: 0, width: viewport.width, height: viewport.height,
      source: options.watermarkImageSource, sourceVersion: options.watermarkImageVersion })
    return { width: viewport.width, height: viewport.height, background: colors.canvas, commands, hyperlinkHits: [], drawingOffset, cellBackground }
  }
  viewport = { ...viewport, headerWidth, headerHeight }
  const paint = cellPaint ?? createSpreadsheetCellPaint(geometry, viewport, options)
  const { panes, hyperlinkHits } = paint
  const selected = new Set(options.selectedCells)
  const active = parseAddress(options.activeCell)
  const inputSelectionRanges = options.selectedRanges?.length
    ? options.selectedRanges
    : active ? [{ startRow: active.row, endRow: active.row, startColumn: active.column, endColumn: active.column }] : []
  const selectionRanges = inputSelectionRanges.map(range => geometry.expandMergedRange(range))
  const primaryRange = active ? geometry.expandMergedRange({ startRow: active.row, endRow: active.row, startColumn: active.column, endColumn: active.column }) : undefined
  const contains = (range: GridRange, row: number, column: number) => row >= range.startRow && row <= range.endRow
    && column >= range.startColumn && column <= range.endColumn
  const commands: DrawCommand[] = []
  const crosshair = options.crosshairHighlight?.enabled ? options.crosshairHighlight : undefined
  const crosshairRanges = crosshair ? crosshairHighlightRanges(options.formulaReferenceRanges ?? selectionRanges,
    geometry.sheet.rowCount, geometry.sheet.columnCount) : []
  const base = paint.background.commands
  let baseIndex = 0
  const appendBase = (end: number) => { while (baseIndex < end) commands.push(base[baseIndex++]!) }
  for (const tint of paint.tintPositions) {
    if ('pane' in tint) {
      if (!crosshair) continue
      const { pane } = tint
      for (const range of crosshairRanges) {
        const rows = pane.rows.filter(row => row >= range.startRow && row <= range.endRow)
        const columns = pane.columns.filter(column => column >= range.startColumn && column <= range.endColumn)
        if (!rows.length || !columns.length) continue
        const start = geometry.cellRect(rows[0]!, columns[0]!, viewport, false)
        const end = geometry.cellRect(rows[rows.length - 1]!, columns[columns.length - 1]!, viewport, false)
        appendBase(tint.index)
        commands.push({ kind: 'rect', x: start.x, y: start.y, width: end.x + end.width - start.x,
          height: end.y + end.height - start.y, fill: crosshair.color, clip: pane.clip })
      }
    } else if (!(primaryRange && contains(primaryRange, tint.row, tint.column))
      && (selected.has(tint.key) || selectionRanges.some(range => contains(range, tint.row, tint.column)))) {
      appendBase(tint.index)
      commands.push({ kind: 'rect', ...tint.rect, fill: interaction.selectionFill, clip: tint.clip })
    }
  }
  const cellBackground = commands.length ? { commands: [...commands, ...base.slice(baseIndex)] } : paint.background
  appendBase(base.length)
  for (const pane of panes) {
    if (pane.clip.width <= 0 || pane.clip.height <= 0) continue
    // A temporary permission mark has no primary cell or selection widgets.
    for (const range of options.protectionPreviewRanges ?? []) {
      const outline = sheetSelectionOutlineCommand(geometry, range, viewport, pane, '#49B811', 1)
      if (outline) commands.push({ ...outline, fill: 'rgba(73, 184, 17, 0.05)' })
    }
    if (options.arrayFormulaRange) {
      const outline = sheetSelectionOutlineCommand(geometry, options.arrayFormulaRange, viewport, pane, interaction.primary, SHEET_GUIDE_STROKE_WIDTH)
      if (outline) commands.push(outline)
    }
    for (const range of options.formulaReferenceRanges ?? []) {
      const outline = sheetSelectionOutlineCommand(geometry, range, viewport, pane, options.formulaReferenceColor ?? interaction.primary, SHEET_GUIDE_STROKE_WIDTH)
      if (outline) commands.push(outline)
    }
    for (let rangeIndex = 0; rangeIndex < selectionRanges.length; rangeIndex += 1) {
      const range = selectionRanges[rangeIndex]!
      const outline = sheetSelectionOutlineCommand(geometry, range, viewport, pane, interaction.primary)
      if (!outline) continue
      const merge = active && geometry.mergeAt(active.row, active.column)
      const editingCellRange = options.editing && active && (merge
        ? range.startRow === merge.startRow && range.endRow === merge.endRow && range.startColumn === merge.startColumn && range.endColumn === merge.endColumn
        : range.startRow === range.endRow && range.startColumn === range.endColumn && active.row === range.startRow && active.column === range.startColumn)
      if (!editingCellRange) commands.push(outline)
      const endpointIsFrozenRow = range.endRow < geometry.frozenRows
      const endpointIsFrozenColumn = range.endColumn < geometry.frozenColumns
      const paneHasEndpoint = pane.rows.some(row => (row < geometry.frozenRows) === endpointIsFrozenRow)
        && pane.columns.some(column => (column < geometry.frozenColumns) === endpointIsFrozenColumn)
      if (rangeIndex === resolveActiveSelectionIndex(selectionRanges.length, options.activeRangeIndex) && !editingCellRange && !options.suppressFillHandle && paneHasEndpoint) {
        const handleSize = SHEET_SELECTION_HANDLE_SIZE
        const rangeEnd = geometry.cellRect(range.endRow, range.endColumn, viewport, false)
        const right = rangeEnd.x + rangeEnd.width, bottom = rangeEnd.y + rangeEnd.height
        commands.push({ kind: 'rect', x: right - handleSize / 2, y: bottom - handleSize / 2, width: handleSize - SHEET_GUIDE_STROKE_WIDTH, height: handleSize - SHEET_GUIDE_STROKE_WIDTH, fill: interaction.primary, stroke: '#ffffff', strokeWidth: SHEET_GUIDE_STROKE_WIDTH, pixelSnap: true, clip: pane.clip })
      }
    }
    const preview = options.fillPreviewRange
    if (preview) {
      const outline = sheetSelectionOutlineCommand(geometry, preview, viewport, pane, interaction.primary, SHEET_GUIDE_STROKE_WIDTH)
      if (outline) commands.push(outline)
    }
  }
  for (const range of options.conditionalFormatPreviewRanges ?? []) commands.push(...sheetRangeDashedOutlineCommands(geometry, range, viewport, options.conditionalFormatPreviewColor))
  if (options.formatPainterSource) commands.push(...sheetCopyOutlineCommands(geometry, options.formatPainterSource, viewport, options.formatPainterColor ?? interaction.primary))
  const drawingOffset = commands.length
  if (options.remotePresence && options.canViewPresenceRange) {
    appendSheetPresence(commands, geometry, viewport, options.remotePresence, options.canViewPresenceRange)
  }
  commands.push({ kind: 'rect', x: 0, y: 0, width: viewport.width, height: headerHeight, fill: interaction.headerBackground })
  commands.push({ kind: 'rect', x: 0, y: headerHeight, width: headerWidth, height: Math.max(0, viewport.height - headerHeight), fill: interaction.headerBackground })
  // Each header spans only its own axis. The four body panes may reference
  // the same header twice; drawing it twice darkens antialiased boundaries.
  const paintedColumns = new Set<boolean>(), paintedRows = new Set<boolean>()
  for (const pane of panes) {
    if (pane.columns.length && pane.clip.width > 0) {
      const fixed = pane.columns[0]! < geometry.frozenColumns
      if (!paintedColumns.has(fixed)) {
        paintedColumns.add(fixed)
        const clip = { x: pane.clip.x, y: geometry.columnOutlineGutterHeight, width: pane.clip.width, height: GRID_HEADER_HEIGHT }
        for (const column of pane.columns) {
          const rect = geometry.cellRect(0, column, viewport, false)
          const highlighted = selectionRanges.some(range => column >= range.startColumn && column <= range.endColumn)
          commands.push({ kind: 'rect', x: rect.x, y: geometry.columnOutlineGutterHeight, width: rect.width, height: GRID_HEADER_HEIGHT, fill: interaction.headerBackground, stroke: interaction.headerBorder, strokeWidth: 1, physicalPixelWidth: true, pixelSnap: true, clip })
          if (highlighted) commands.push({ kind: 'rect', x: rect.x, y: geometry.columnOutlineGutterHeight, width: rect.width, height: GRID_HEADER_HEIGHT, fill: selectionRanges.some(range => range.rangeType === 2 && column >= range.startColumn && column <= range.endColumn) ? interactionTint(interaction.primary, .3) : interaction.headerActiveBackground, clip })
          commands.push({ kind: 'text', x: rect.x + rect.width / 2, y: geometry.columnOutlineGutterHeight + GRID_HEADER_HEIGHT / 2, text: columnLabel(column), font: SHEET_HEADER_FONT, color: interaction.headerText, align: 'center', baseline: 'middle', clip })
          if (highlighted) commands.push({ kind: 'line', x1: rect.x, y1: headerHeight + .5, x2: rect.x + rect.width, y2: headerHeight + .5, color: interaction.primary, width: 1, pixelSnap: true, clip: { ...clip, height: clip.height + 1 } })
        }
      }
    }
    if (pane.rows.length && pane.clip.height > 0) {
      const fixed = pane.rows[0]! < geometry.frozenRows
      if (!paintedRows.has(fixed)) {
        paintedRows.add(fixed)
        const clip = { x: geometry.rowOutlineGutterWidth, y: pane.clip.y, width: GRID_HEADER_WIDTH, height: pane.clip.height }
        for (const row of pane.rows) {
          const rect = geometry.cellRect(row, 0, viewport, false)
          const highlighted = selectionRanges.some(range => row >= range.startRow && row <= range.endRow)
          commands.push({ kind: 'rect', x: geometry.rowOutlineGutterWidth, y: rect.y, width: GRID_HEADER_WIDTH, height: rect.height, fill: interaction.headerBackground, stroke: interaction.headerBorder, strokeWidth: 1, physicalPixelWidth: true, pixelSnap: true, clip })
          if (highlighted) commands.push({ kind: 'rect', x: geometry.rowOutlineGutterWidth, y: rect.y, width: GRID_HEADER_WIDTH, height: rect.height, fill: selectionRanges.some(range => range.rangeType === 1 && row >= range.startRow && row <= range.endRow) ? interactionTint(interaction.primary, .3) : interaction.headerActiveBackground, clip })
          commands.push({ kind: 'text', x: geometry.rowOutlineGutterWidth + GRID_HEADER_WIDTH / 2, y: rect.y + rect.height / 2, text: String(row + 1), font: SHEET_HEADER_FONT, color: interaction.headerText, align: 'center', baseline: 'middle', clip })
          if (highlighted) commands.push({ kind: 'line', x1: headerWidth + .5, y1: rect.y, x2: headerWidth + .5, y2: rect.y + rect.height, color: interaction.primary, width: 1, pixelSnap: true, clip: { ...clip, width: clip.width + 1 } })
        }
      }
    }
  }
  commands.push({ kind: 'rect', x: 0, y: 0, width: headerWidth, height: headerHeight, fill: interaction.headerBackground })
  commands.push({ kind: 'rect', x: geometry.rowOutlineGutterWidth, y: geometry.columnOutlineGutterHeight, width: GRID_HEADER_WIDTH, height: GRID_HEADER_HEIGHT, fill: interaction.headerCornerBackground, stroke: interaction.headerBorder, physicalPixelWidth: true, pixelSnap: true })
  commands.push({ kind: 'line', x1: headerWidth - 13, y1: headerHeight - 5, x2: headerWidth - 5, y2: headerHeight - 13, color: interaction.headerMarker, width: 3 })
  const gutterWidth = geometry.rowOutlineGutterWidth, gutterHeight = geometry.columnOutlineGutterHeight
  if (gutterWidth) commands.push({ kind: 'rect', x: 0, y: 0, width: gutterWidth, height: viewport.height, fill: interaction.headerBackground })
  if (gutterHeight) commands.push({ kind: 'rect', x: 0, y: 0, width: viewport.width, height: gutterHeight, fill: interaction.headerBackground })
  if (gutterWidth) commands.push({ kind: 'line', x1: gutterWidth, y1: 0, x2: gutterWidth, y2: viewport.height, color: interaction.headerBorder, width: 1, pixelSnap: true })
  if (gutterHeight) commands.push({ kind: 'line', x1: 0, y1: gutterHeight, x2: viewport.width, y2: gutterHeight, color: interaction.headerBorder, width: 1, pixelSnap: true })
  for (const line of geometry.outlineBracketLines(viewport)) commands.push({ kind: 'line', x1: line.x1, y1: line.y1, x2: line.x2, y2: line.y2,
    color: options.hoveredOutlineId === line.groupId ? interaction.primary : interaction.outline, width: 2, pixelSnap: true })
  const freezeWidth = 2 * Math.min(1, z)
  if (!options.suppressFreezeGuides && geometry.frozenRows) { const y = headerHeight + geometry.frozenHeight * z; commands.push({ kind: 'rect', x: 0, y: y - freezeWidth, width: viewport.width, height: freezeWidth, fill: interaction.frozen }) }
  if (!options.suppressFreezeGuides && geometry.frozenColumns) { const x = headerWidth + geometry.frozenWidth * z; commands.push({ kind: 'rect', x: x - freezeWidth, y: 0, width: freezeWidth, height: viewport.height, fill: interaction.frozen }) }
  if (options.watermarkImageSource) commands.push({ kind: 'image', x: 0, y: 0, width: viewport.width, height: viewport.height,
    source: options.watermarkImageSource, sourceVersion: options.watermarkImageVersion })
  return { width: viewport.width, height: viewport.height, background: '#ffffff', commands, hyperlinkHits, drawingOffset, cellBackground }
}

/** Compose a new command array without revisiting cells, formats or text layout. */
export function composeSpreadsheetScene(layers: SpreadsheetSceneLayers, geometry: SpreadsheetGeometry, viewport: GridViewport,
  options: SpreadsheetDrawingSceneOptions): SpreadsheetScene {
  const headerWidth = geometry.headerWidth, headerHeight = geometry.headerHeight
  viewport = { ...viewport, headerWidth, headerHeight }
  const drawingCommands: DrawCommand[] = [], panes = geometry.panes(viewport)
  for (const command of options.overlayCommands ?? []) {
    if (!command.drawingRef) { drawingCommands.push(transformOverlayCommand(command, viewport)); continue }
    for (const pane of panes) {
      if (!pane.clip.width || !pane.clip.height) continue
      const frozenX = geometry.frozenColumns > 0 && pane.clip.x === headerWidth,
        frozenY = geometry.frozenRows > 0 && pane.clip.y === headerHeight,
        projected = transformOverlayCommand(command, { ...viewport,
          scrollLeft: geometry.sheetOriginX * viewport.zoom + (frozenX ? 0 : viewport.scrollLeft),
          scrollTop: geometry.sheetOriginY * viewport.zoom + (frozenY ? 0 : viewport.scrollTop) })
      projected.clip = projected.clip ? intersectRect(projected.clip, pane.clip) : pane.clip
      if (projected.clip.width > 0 && projected.clip.height > 0) drawingCommands.push(projected)
    }
  }
  drawingCommands.push(...(options.imageCommands ?? []))
  const { drawingOffset, cellBackground, commands, ...scene } = layers
  // Presence, headers and watermark retain their original order above drawings.
  return { ...scene, retainedBackground: cellBackground, commands: [...commands.slice(0, drawingOffset),
    ...orderSheetDrawingCommands(drawingCommands, options.drawingOrder), ...commands.slice(drawingOffset)] }
}

const compoundDiagonalSegments = [
  ['topLeftBottomCenter', 0, 0, .5, 1], ['topLeftMiddleRight', 0, 0, 1, .5],
  ['middleLeftTopRight', 0, .5, 1, 0], ['bottomCenterTopRight', .5, 1, 1, 0],
] as const

function borderEdge(raw: unknown): { style: string; color: string } | undefined {
  if (!raw) return undefined
  const edge = typeof raw === 'object' ? raw as Record<string, unknown> : undefined
  const style = typeof raw === 'string' ? raw.split(':')[0] : edge?.style
  if (typeof style !== 'string' || style === 'none' || style === '') return undefined
  const color = (typeof edge?.color === 'string' ? edge.color : typeof raw === 'string' ? raw.split(':')[1] : undefined) || SHEET_DEFAULT_TEXT_COLOR
  return { style, color }
}

function transformOverlayCommand(command: DrawCommand, viewport: GridViewport): DrawCommand {
  const { width: headerWidth, height: headerHeight } = gridViewportHeaders(viewport)
  const transformRect = (rect: RenderRect): RenderRect => ({
    x: headerWidth + (rect.x - GRID_HEADER_WIDTH) * viewport.zoom - viewport.scrollLeft,
    y: headerHeight + (rect.y - GRID_HEADER_HEIGHT) * viewport.zoom - viewport.scrollTop,
    width: rect.width * viewport.zoom,
    height: rect.height * viewport.zoom,
  })
  const clip = command.clip ? transformRect(command.clip) : undefined
  if (command.matrix) {
    const m = command.matrix
    return { ...command, matrix: { a: m.a * viewport.zoom, b: m.b * viewport.zoom, c: m.c * viewport.zoom, d: m.d * viewport.zoom,
      e: headerWidth + (m.e - GRID_HEADER_WIDTH) * viewport.zoom - viewport.scrollLeft,
      f: headerHeight + (m.f - GRID_HEADER_HEIGHT) * viewport.zoom - viewport.scrollTop }, ...(clip ? { clip } : {}) }
  }
  const clips = { ...(clip ? { clip } : {}), ...(command.localClip ? { localClip: transformRect(command.localClip) } : {}) }
  if (command.kind === 'rect') return { ...command, ...transformRect(command),
    ...(command.pattern ? { pattern: { ...command.pattern, unit: command.pattern.unit * viewport.zoom } } : {}), strokeWidth: command.strokeWidth === undefined ? undefined : command.strokeWidth * viewport.zoom, ...clips }
  if (command.kind === 'line') return {
    ...command,
    x1: headerWidth + (command.x1 - GRID_HEADER_WIDTH) * viewport.zoom - viewport.scrollLeft,
    y1: headerHeight + (command.y1 - GRID_HEADER_HEIGHT) * viewport.zoom - viewport.scrollTop,
    x2: headerWidth + (command.x2 - GRID_HEADER_WIDTH) * viewport.zoom - viewport.scrollLeft,
    y2: headerHeight + (command.y2 - GRID_HEADER_HEIGHT) * viewport.zoom - viewport.scrollTop,
    width: command.width === undefined ? undefined : command.width * viewport.zoom,
    ...clips,
  }
  if (command.kind === 'polygon') return {
    ...command,
    points: command.points.map((point) => ({ x: headerWidth + (point.x - GRID_HEADER_WIDTH) * viewport.zoom - viewport.scrollLeft,
      y: headerHeight + (point.y - GRID_HEADER_HEIGHT) * viewport.zoom - viewport.scrollTop })),
    ...clips,
  }
  if (command.kind === 'text') return {
    ...command,
    x: headerWidth + (command.x - GRID_HEADER_WIDTH) * viewport.zoom - viewport.scrollLeft,
    y: headerHeight + (command.y - GRID_HEADER_HEIGHT) * viewport.zoom - viewport.scrollTop,
    font: command.font.replace(/(\d+(?:\.\d+)?)px/g, (_match, size: string) => `${Number(size) * viewport.zoom}px`),
    maxWidth: command.maxWidth === undefined ? undefined : command.maxWidth * viewport.zoom,
    ...clips,
  }
  return { ...command, ...transformRect(command), ...clips }
}
