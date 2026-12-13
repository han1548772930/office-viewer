import { formulaSpillRange, readFormulaSpill } from '../features/formula/formula-spill.ts'
import { DEFAULT_SHEET_ROW_COUNT, DEFAULT_SHEET_COLUMN_COUNT, defaultCellStyle, type CellRange, type CellScalar, type CellStyle, type PivotShowDataAsInfo, type PivotTableModel, type SheetTableModel, type SheetConditionalFormatRule, type SheetRangeProtectionRule, type SheetWorksheetProtectionRule, type SpreadsheetCell, type SpreadsheetSheet, type WorkbookModel } from '../domain/model.ts'
import { bindImportedWorkbookRevisions } from './workbook-revisions-source.ts'
import { normalizeWorkbookSparkline } from './workbookSparkline.ts'
import { conditionalFormatRuleTypes, normalizeConditionalFormatOfficeSource } from '../features/conditional-formatting/conditional-format-office-source.ts'
import { assertWorkbookConditionalFormatBudget } from '../features/conditional-formatting/conditional-format-workbook-budget.ts'
import { NATIVE_CELL_STYLE_PROPERTIES, type ParseEnvelope } from './contracts.ts'
import { cloneModel } from '../domain/serialization.ts'
import { normalizeWorkbookCalculationSettings } from '../domain/workbook-calculation.ts'
import { normalizeNativeSheetCellPattern } from '../domain/sheet-cell-pattern-fill.ts'
import { array, finite, positive, record, text } from './validation.ts'
import { normalizeSheetSortPredicate, sheetSortLevelKey } from '../features/sheet-sort-filter/sheet-sort-predicate.ts'
import { normalizeLegacySortHint, normalizeWorksheetSortState } from './workbookSortState.ts'
import { normalizeLegacyQueryTables } from '../features/sheet-workbench/sheet-legacy-queries.ts'
import { canonicalSheetAxisSpans } from '../domain/sheet-axis.ts'
import { normalizeWorkbookAxisDimensions } from './workbookAxisDimensions.ts'
import { normalizeWorkbookAutoFilter } from './workbookAutoFilter.ts'
import { normalizeWorkbookDataValidations } from './workbookDataValidation.ts'
import { normalizeWorkbookCharts } from './workbookCharts.ts'
import { normalizePivotCollapseInfo } from '../features/pivot/services/pivot-axis-state.ts'
import { normalizePivotAxisOutput } from '../features/pivot/services/pivot-axis-output-normalization.ts'
import { readPivotFieldAuthorState } from './pivot-author-state.ts'
import { bindNativePivotOutputCells } from './pivot-output-ownership.ts'
import { refreshAutoFilter } from '../features/sheet-sort-filter/sort-filter-engine.ts'
import { getPivotShowDataAsBaseFieldIds, PIVOT_SHOW_DATA_AS_RULES, pivotShowDataAsItemKey } from '../features/pivot/services/pivot-show-data-as.ts'
import { normalizeSlicerCaches } from '../features/slicer/slicer-connections.ts'
import { importSlicerStyleResources } from '../features/slicer/slicer-style-resources.ts'
import { importNativeSlicerControls } from './slicerWorkbookImport.ts'
import { applySheetOutlineImport, reconcileSheetOutlineImportedVisibility } from '../features/sheet-outline/sheet-outline-import.ts'
import { applyWorkbookFormulaCalendarSource, normalizeWorkbookFormulaCalendarSource } from './workbookFormulaCalendar.ts'
import { normalizeSheetWatermark } from '../features/sheet-watermark/sheet-watermark-model.ts'
import { normalizeSheetCellNotes } from '../domain/sheet-cell-notes.ts'
import { assertWorkbookCellThreadBudget, normalizeNativeThreadPeople, normalizeSheetCellThreads } from '../domain/sheet-cell-threads.ts'
import { applyImportedWorkbookPrintSettings } from './workbookPrintSettings.ts'
import { applyImportedSheetShapes, applyImportedNativeDrawingAnchors, applyImportedShapeDrawingState, rebindImportedShapeChartOwners } from './workbookShapes.ts'
import { applyImportedWorkbookCellImages, applyImportedWorkbookImages } from './workbookImages.ts'
import { initializeWorkbookDrawingStates } from '../features/sheet-drawings/sheet-drawing-model-lifecycle.ts'
import { conditionalFormatUtf8Size } from '../features/conditional-formatting/conditional-format-source-budget.ts'
import { normalizeWorkbookNativeFormula } from './workbookNativeFormula.ts'
import { fixedFormulaRange, indexFixedFormulaRanges, isNativeDynamicArrayFormula } from '../features/formula/formula-fixed-array.ts'
import { sheetCommandRangeIndexAt } from '../features/sheet-workbench/sheet-range-command.ts'
import { normalizeSheetTableColumnPublicSource } from '../features/sheet-tables/sheet-table-column-source.ts'
import { normalizeSheetTableMeta } from '../features/sheet-tables/sheet-table-meta.ts'
import { normalizeSheetTableTotalsRowSource, hydrateSheetTableTotalsStyleDependencies } from '../features/sheet-tables/sheet-table-totals-source.ts'
import { normalizeSheetRangeThemeStyle } from '../features/sheet-workbench/sheet-range-theme-style.ts'
import { normalizeSheetStyleInput } from '../features/sheet-workbench/sheet-style-inheritance.ts'
import { sheetFontScript } from '../features/sheet-workbench/sheet-font-script.ts'
import { normalizeWorkbookNativeTableTheme, normalizeWorkbookNativeTableThemes, normalizeWorkbookTableThemes,
  type WorkbookTableThemeSourceBudget } from './workbookTableThemes.ts'
import { restoreNativeSheetEmbedTabs } from './office-embedding-interop'
import { hydrateNativeSheetOfficeEmbeds } from './office-native-sheet-embedding'
import { normalizeDocument } from './documentNormalizer'
import { normalizeNativeEditableRanges } from '../domain/sheet-native-editable-ranges.ts'
import { normalizeNativeSheetProtection } from '../domain/sheet-native-protection.ts'
import { normalizeWorkbookExternalLinks } from '../domain/sheet-external-links.ts'
import { normalizeNativeWorkbookProtection } from '../domain/workbook-native-protection.ts'
import { bindImportedWorkbookViews } from '../domain/workbook-views.ts'
import { normalizeNativeCellMetadataBinding, normalizeNativeCellMetadataCatalog } from '../features/formula/native-cell-metadata.ts'

function normalizeParsedCellStyle(style: Record<string, unknown>, axis = false): CellStyle {
  const font = record(style.font)
  const sourceRotation = finite(style.rotation)
  const wrap = style.wrap === true
  const base = defaultCellStyle()
  const patternFill = normalizeNativeSheetCellPattern(style.fillPattern, style.fillForeground, style.fillBackground)
  return {
    ...base,
    font: {
      family: text(font.name, base.font.family), size: positive(font.sizePt, base.font.size),
      bold: font.bold === true, italic: font.italic === true, underline: font.underline === true,
      strike: font.strikethrough === true, color: text(font.color) || null,
      script: sheetFontScript(font.script),
    },
    fill: patternFill ? patternFill.background ?? null : text(style.fill) || null,
    ...(patternFill ? { patternFill } : {}),
    numberFormat: text(style.numberFormat, 'General'),
    horizontal: style.horizontal === 'left' || style.horizontal === 'center' || style.horizontal === 'right' || style.horizontal === 'justify' ? style.horizontal : 'general',
    // ONLYOFFICE sdkjs 9d213886, cell/model/Serialize.js: default Align.ver is Bottom.
    vertical: style.vertical === 'top' ? 'top' : style.vertical === 'middle' || style.vertical === 'center' ? 'middle' : 'bottom',
    wrap, rotation: sourceRotation === 255 ? 0 : sourceRotation,
    rotationVertical: style.rotationVertical === true || sourceRotation === 255, indent: finite(style.indent),
    shrinkToFit: !wrap && style.shrinkToFit === true, border: record(style.border), metadata: style,
    ...(axis || style.protection != null ? { protection: {
      locked: record(style.protection).locked !== false, hidden: record(style.protection).hidden === true,
    } } : {}),
  }
}

function normalizeCell(value: unknown): SpreadsheetCell {
  const raw = record(value)
  const row = Math.max(0, Math.floor(finite(raw.row)))
  const col = Math.max(0, Math.floor(finite(raw.col)))
  const scalar: CellScalar = raw.value === null || typeof raw.value === 'string' ||
    typeof raw.value === 'boolean' || (typeof raw.value === 'number' && Number.isFinite(raw.value)) ? raw.value : null
  const formula = typeof raw.formula === 'string' && raw.formula.length ? (raw.formula.startsWith('=') ? raw.formula : '='+raw.formula) : null
  const cell: SpreadsheetCell = {
    id: row+':'+col, row, col, value: scalar, formula,
    display: text(raw.display, scalar === null ? '' : String(scalar)),
    dataType: text(raw.dataType),
    cachedDataType: typeof raw.cachedDataType === 'string' ? raw.cachedDataType : null,
    richText: array(raw.richText).map(record),
    hyperlink: typeof raw.hyperlink === 'string' ? raw.hyperlink : null,
    sparkline: normalizeWorkbookSparkline(raw.sparkline, row, col),
    style: normalizeParsedCellStyle(record(raw.style)),
    metadata: { source: raw, ...(typeof raw.hyperlinkTooltip === 'string' ? { hyperlinkTooltip: raw.hyperlinkTooltip } : {}),
      ...(record(raw.metadata).xmlDataDate1900 === true ? { xmlDataDate1900: true } : {}),
      ...(record(raw.metadata).nativeCellMetadata === undefined ? {} : { nativeCellMetadata: normalizeNativeCellMetadataBinding(record(raw.metadata).nativeCellMetadata) }),
      ...normalizeWorkbookNativeFormula(raw.nativeFormula, { row, col, formula }) },
  }
  if (raw.directStyleProperties !== undefined) {
    const allowed = NATIVE_CELL_STYLE_PROPERTIES
    if (!Array.isArray(raw.directStyleProperties) || raw.directStyleProperties.some(property => !allowed.some(key => key === property))) throw new TypeError('TABLE_STYLE_INVALID: 单元格原生格式归属无效。')
    cell.authoredStyle = {}
    cell.styleMaterialized = true
    for (const property of allowed) if (raw.directStyleProperties.includes(property)) Object.assign(cell.authoredStyle, { [property]: cloneModel(cell.style[property]) })
  }
  if (raw.authoredStyle !== undefined) {
    const direct = normalizeSheetStyleInput(record(raw.authoredStyle))
    if (direct === null || typeof direct === 'string') throw new TypeError('TABLE_STYLE_INVALID: 原生格式来源必须是样式对象。')
    cell.authoredStyle = direct
    cell.styleMaterialized = true
  }
  applyImportedWorkbookCellImages(cell, raw)
  return cell
}

function normalizeSheet(value: unknown, index: number, id: string, reconcileFilters: Array<(workbook: WorkbookModel) => void>): SpreadsheetSheet {
  const raw = record(value)
  const sheetId = `${id}-sheet-${index}`
  const { cellNotes: importedNotes, cellThreads: importedThreads, ...sheetSource } = raw
  const cellNotes = importedNotes === undefined ? undefined : normalizeSheetCellNotes(importedNotes)
  const cellThreads = importedThreads === undefined ? undefined : normalizeSheetCellThreads(importedThreads)
  const axis = normalizeWorkbookAxisDimensions(raw)
  const autoFilter = normalizeWorkbookAutoFilter(raw.autoFilter)
  const axisSource = record(raw.sourceAxisDimensions)
  const sortInfo = normalizeWorksheetSortState(raw.sortInfo)
  const legacySortHint = normalizeLegacySortHint(raw.legacySortHint ?? axisSource.spreadsheetMlSorting)
  const legacyQueryTables = normalizeLegacyQueryTables(raw.legacyQueryTables)
  const cells: Record<string, SpreadsheetCell> = {}
  let rowCount = axis.rowCount ?? DEFAULT_SHEET_ROW_COUNT
  let columnCount = axis.columnCount ?? DEFAULT_SHEET_COLUMN_COUNT
  for (const note of cellNotes ?? []) { rowCount = Math.max(rowCount, note.row + 1); columnCount = Math.max(columnCount, note.col + 1) }
  for (const thread of cellThreads ?? []) { rowCount = Math.max(rowCount, thread.row + 1); columnCount = Math.max(columnCount, thread.col + 1) }
  const nativeArrayCaches: CellRange[] = []
  for (const source of array(raw.cells)) {
    const cell = normalizeCell(source)
    cells[cell.id] = cell
    const spill = isNativeDynamicArrayFormula(cell) && readFormulaSpill(cell)
    const range = spill ? formulaSpillRange({ row: cell.row, column: cell.col }, spill) : fixedFormulaRange(cell, cell.row, cell.col)
    if (range) nativeArrayCaches.push(range)
    rowCount = Math.max(rowCount, (range?.endRow ?? cell.row) + 1)
    columnCount = Math.max(columnCount, (range?.endCol ?? cell.col) + 1)
  }
  if (nativeArrayCaches.length) {
    const index = indexFixedFormulaRanges(nativeArrayCaches)
    for (const cell of Object.values(cells)) {
      const owner = sheetCommandRangeIndexAt(index, cell.row, cell.col)
      if (owner === undefined) continue
      const range = nativeArrayCaches[owner]!, rowOffset = cell.row - range.startRow, columnOffset = cell.col - range.startCol
      if (rowOffset === 0 && columnOffset === 0) continue
      if (cell.formula) throw new TypeError('ARRAY_SOURCE_INVALID: a native output range contains an independent formula.')
      cell.metadata = { ...cell.metadata, formulaSpillOwner: { version: 1, sheetId, row: range.startRow, column: range.startCol, rowOffset, columnOffset } }
    }
  }
  const dimensions = record(raw.dimensions)
  if (raw.mergedRanges !== undefined && !Array.isArray(raw.mergedRanges)) {
    throw new TypeError('合并单元格范围无效。')
  }
  const mergedRanges = array(raw.mergedRanges).map(value => {
    const range = record(value)
    const startRow = range.firstRow ?? range.startRow, startCol = range.firstCol ?? range.startCol
    const endRow = range.lastRow ?? range.endRow, endCol = range.lastCol ?? range.endCol
    if (typeof startRow !== 'number' || typeof startCol !== 'number' || typeof endRow !== 'number' || typeof endCol !== 'number'
      || ![startRow, startCol, endRow, endCol].every(Number.isSafeInteger)
      || startRow < 0 || startCol < 0 || endRow < startRow || endCol < startCol
      || endRow > 1_048_575 || endCol > 16_383) throw new TypeError('合并单元格范围无效。')
    rowCount = Math.max(rowCount, endRow + 1)
    columnCount = Math.max(columnCount, endCol + 1)
    return { startRow, startCol, endRow, endCol }
  })
  const frozen = record(raw.freezePanes)
  const dataValidations = normalizeWorkbookDataValidations(raw.dataValidations)
  // The workbook guard has counted this exact property representation before
  // any clone. Materialize it before projecting fields so pure toJSON keys do
  // not change when an individual rule or extension is cloned at another root.
  const conditionalInput: unknown[] = Array.isArray(raw.conditionalFormats)
    ? cloneModel({ conditionalFormats: raw.conditionalFormats }).conditionalFormats : []
  const conditionalFormats = conditionalInput.flatMap((value): SheetConditionalFormatRule[] => {
    const item = record(value)
    if (typeof item.id !== 'string' || typeof item.type !== 'string') return []
    if (!conditionalFormatRuleTypes.includes(item.type as SheetConditionalFormatRule['type'])) return []
    const officeSource = normalizeConditionalFormatOfficeSource(item.officeSource)
    if (item.type === 'office' && !officeSource) throw new TypeError('源文件条件格式缺少往返来源。')
    const operators: Record<string, SheetConditionalFormatRule['operator']> = {
      equal: 'equal', notequal: 'notEqual', greaterthan: 'greaterThan', greaterthanorequal: 'greaterThanOrEqual',
      lessthan: 'lessThan', lessthanorequal: 'lessThanOrEqual', between: 'between', notbetween: 'notBetween',
    }
    const operator = typeof item.operator === 'string' ? operators[item.operator.toLowerCase()] ?? item.operator : undefined
    if (!Array.isArray(item.ranges) || !item.ranges.length) throw new TypeError('条件格式范围无效。')
    const ranges = array(item.ranges).flatMap(rangeValue => {
      const range = record(rangeValue)
      const startRow = finite(range.startRow, -1), startCol = finite(range.startCol, -1)
      const endRow = finite(range.endRow, -1), endCol = finite(range.endCol, -1)
      return Number.isInteger(startRow) && Number.isInteger(startCol) && Number.isInteger(endRow) && Number.isInteger(endCol) &&
        startRow >= 0 && startCol >= 0 && endRow >= startRow && endCol >= startCol && endRow <= 1_048_575 && endCol <= 16_383
        ? [{ startRow, startCol, endRow, endCol }]
        : []
    })
    if (ranges.length !== array(item.ranges).length) throw new TypeError('条件格式范围无效。')
    if (!ranges.length || (item.type === 'cellIs' && (!operator || typeof item.formula1 !== 'string'))) return []
    const formulaAnchor = record(item.formulaAnchor)
    if (item.formulaAnchor !== undefined && (typeof formulaAnchor.row !== 'number' || typeof formulaAnchor.col !== 'number'
      || !Number.isSafeInteger(formulaAnchor.row) || !Number.isSafeInteger(formulaAnchor.col)
      || formulaAnchor.row < 0 || formulaAnchor.row > 1_048_575 || formulaAnchor.col < 0 || formulaAnchor.col > 16_383)) {
      throw new TypeError('条件格式公式基准无效。')
    }
    const style = record(item.style)
    const config = record(item.config)
    const extensions = (source: Record<string, unknown>, known: readonly string[]): Record<string, unknown> =>
      cloneModel(Object.fromEntries(Object.entries(source).filter(([key]) => !known.includes(key))))
    const normalizeValueConfig = (input: unknown): { type: string; value?: number | string } | undefined => {
      const value = record(input)
      if (typeof value.type !== 'string') return undefined
      return { ...extensions(value, ['type', 'value']), type: value.type, ...(typeof value.value === 'string' || typeof value.value === 'number' ? { value: value.value } : {}) }
    }
    const thresholds = array(config.thresholds).flatMap(entry => {
      const threshold = record(entry), value = normalizeValueConfig(threshold.value)
      return value && typeof threshold.color === 'string' ? [{ ...extensions(threshold, ['value', 'color']), value, color: threshold.color }] : []
    })
    const icons = array(config.icons).flatMap(entry => {
      const icon = record(entry), value = normalizeValueConfig(icon.value)
      return value ? [{ ...extensions(icon, ['value', 'operator', 'iconType', 'iconId']), value, ...(typeof icon.operator === 'string' ? { operator: icon.operator } : {}), ...(typeof icon.iconType === 'string' ? { iconType: icon.iconType } : {}), ...(typeof icon.iconId === 'string' || typeof icon.iconId === 'number' ? { iconId: String(icon.iconId) } : {}) }] : []
    })
    return [{
      ...extensions(item, ['id', 'type', 'subType', 'ranges', 'formulaAnchor', 'operator', 'formula1', 'formula2', 'value', 'isBottom', 'isPercent', 'stdDev', 'config', 'style', 'priority', 'stopIfTrue', 'metadata', 'officeSource']),
      id: item.id, type: item.type as SheetConditionalFormatRule['type'], ranges,
      ...(typeof formulaAnchor.row === 'number' && typeof formulaAnchor.col === 'number' ? { formulaAnchor: { row: formulaAnchor.row, col: formulaAnchor.col } } : {}),
      ...(typeof item.subType === 'string' ? { subType: item.subType as SheetConditionalFormatRule['subType'] } : {}),
      operator: operator ?? '', formula1: typeof item.formula1 === 'string' ? item.formula1 : '',
      ...(typeof item.formula2 === 'string' ? { formula2: item.formula2 } : {}),
      ...(typeof item.value === 'string' || typeof item.value === 'number' || Array.isArray(item.value) ? { value: cloneModel(item.value) as string | number | [number, number] } : {}),
      ...(typeof item.isBottom === 'boolean' ? { isBottom: item.isBottom } : {}),
      ...(typeof item.isPercent === 'boolean' ? { isPercent: item.isPercent } : {}),
      ...(typeof item.stdDev === 'number' ? { stdDev: item.stdDev } : {}),
      ...(Object.keys(config).length ? { config: {
        ...extensions(config, ['min', 'max', 'isGradient', 'positiveColor', 'nativeColor', 'thresholds', 'icons', 'isShowValue', 'iconSet', 'reverse', 'minLength', 'maxLength', 'border', 'borderColor', 'negativeBorderColor', 'axisColor', 'negativeBarColorSameAsPositive', 'negativeBarBorderColorSameAsPositive', 'direction', 'axisPosition']),
        ...(normalizeValueConfig(config.min) ? { min: normalizeValueConfig(config.min) } : {}),
        ...(normalizeValueConfig(config.max) ? { max: normalizeValueConfig(config.max) } : {}),
        ...(typeof config.isGradient === 'boolean' ? { isGradient: config.isGradient } : {}),
        ...(typeof config.positiveColor === 'string' ? { positiveColor: config.positiveColor } : {}),
        ...(typeof config.nativeColor === 'string' ? { nativeColor: config.nativeColor } : {}),
        ...(thresholds.length ? { thresholds } : {}), ...(icons.length ? { icons } : {}),
        ...(typeof config.isShowValue === 'boolean' ? { isShowValue: config.isShowValue } : {}),
        ...(typeof config.iconSet === 'string' ? { iconSet: config.iconSet } : {}),
        ...(typeof config.reverse === 'boolean' ? { reverse: config.reverse } : {}),
        ...(typeof config.minLength === 'number' ? { minLength: config.minLength } : {}),
        ...(typeof config.maxLength === 'number' ? { maxLength: config.maxLength } : {}),
        ...(typeof config.border === 'boolean' ? { border: config.border } : {}),
        ...(typeof config.borderColor === 'string' ? { borderColor: config.borderColor } : {}),
        ...(typeof config.negativeBorderColor === 'string' ? { negativeBorderColor: config.negativeBorderColor } : {}),
        ...(typeof config.axisColor === 'string' ? { axisColor: config.axisColor } : {}),
        ...(typeof config.negativeBarColorSameAsPositive === 'boolean' ? { negativeBarColorSameAsPositive: config.negativeBarColorSameAsPositive } : {}),
        ...(typeof config.negativeBarBorderColorSameAsPositive === 'boolean' ? { negativeBarBorderColorSameAsPositive: config.negativeBarBorderColorSameAsPositive } : {}),
        ...(typeof config.direction === 'string' && ['context', 'leftToRight', 'rightToLeft'].includes(config.direction) ? { direction: config.direction as NonNullable<SheetConditionalFormatRule['config']>['direction'] } : {}),
        ...(typeof config.axisPosition === 'string' && ['automatic', 'middle', 'none'].includes(config.axisPosition) ? { axisPosition: config.axisPosition as NonNullable<SheetConditionalFormatRule['config']>['axisPosition'] } : {}),
      } } : {}),
      style: {
        ...extensions(style, ['fill', 'fontColor', 'bold', 'italic', 'underline', 'strike']),
        ...(typeof style.fill === 'string' ? { fill: style.fill } : {}),
        ...(typeof style.fontColor === 'string' ? { fontColor: style.fontColor } : {}),
        ...(typeof style.bold === 'boolean' ? { bold: style.bold } : {}),
        ...(typeof style.italic === 'boolean' ? { italic: style.italic } : {}),
        ...(typeof style.underline === 'boolean' ? { underline: style.underline } : {}),
        ...(typeof style.strike === 'boolean' ? { strike: style.strike } : {}),
      },
      priority: Math.max(1, Math.floor(finite(item.priority, 1))), stopIfTrue: item.stopIfTrue === true,
      ...(Object.keys(record(item.metadata)).length ? { metadata: cloneModel(record(item.metadata)) } : {}),
      ...(officeSource ? { officeSource } : {}),
    }]
  })
  const rangeProtectionRules = array(raw.rangeProtectionRules).flatMap((value): SheetRangeProtectionRule[] => {
    const item = record(value)
    const id = typeof item.id === 'string' ? item.id : ''
    const permissionId = typeof item.permissionId === 'string' ? item.permissionId : id
    const ownerUserId = typeof item.ownerUserId === 'string' ? item.ownerUserId : ''
    const ranges = array(item.ranges).flatMap(rangeValue => {
      const range = record(rangeValue)
      const startRow = finite(range.startRow, -1), startCol = finite(range.startCol, -1)
      const endRow = finite(range.endRow, -1), endCol = finite(range.endCol, -1)
      return Number.isInteger(startRow) && Number.isInteger(startCol) && Number.isInteger(endRow) && Number.isInteger(endCol) &&
        startRow >= 0 && startCol >= 0 && endRow >= startRow && endCol >= startCol && endRow <= 1_048_575 && endCol <= 16_383
        ? [{ startRow, startCol, endRow, endCol }]
        : []
    })
    if (!id || !permissionId || !ownerUserId || !ranges.length) return []
    return [{
      id, permissionId, ownerUserId, ranges,
      description: typeof item.description === 'string' ? item.description : undefined,
      allowedUserIds: array(item.allowedUserIds).filter((userId): userId is string => typeof userId === 'string'),
      editState: item.editState === 'designedUserCanEdit' ? 'designedUserCanEdit' : 'onlyMe',
      viewState: item.viewState === 'noOneElseCanView' ? 'noOneElseCanView' : 'othersCanView',
      metadata: record(item.metadata),
    }]
  })
  const worksheetProtectionInput = record(raw.worksheetProtection)
  const worksheetProtection: SheetWorksheetProtectionRule | undefined = typeof worksheetProtectionInput.id === 'string' &&
    typeof worksheetProtectionInput.permissionId === 'string' &&
    typeof worksheetProtectionInput.ownerUserId === 'string'
    ? {
      id: worksheetProtectionInput.id,
      permissionId: worksheetProtectionInput.permissionId,
      unitType: 'worksheet' as const,
      description: typeof worksheetProtectionInput.description === 'string' ? worksheetProtectionInput.description : undefined,
      ownerUserId: worksheetProtectionInput.ownerUserId,
      allowedUserIds: array(worksheetProtectionInput.allowedUserIds).filter((userId): userId is string => typeof userId === 'string'),
      editState: worksheetProtectionInput.editState === 'designedUserCanEdit' ? 'designedUserCanEdit' as const : 'onlyMe' as const,
      viewState: worksheetProtectionInput.viewState === 'noOneElseCanView' ? 'noOneElseCanView' as const : 'othersCanView' as const,
    }
    : undefined
  const normalized: SpreadsheetSheet = {
    id: sheetId, name: text(raw.name, 'Sheet'+(index+1)),
    visible: raw.visible !== false && !['hidden', 'veryhidden'].includes(text(raw.visible).toLowerCase()),
    cells,
    mergedRanges,
    axisUnit: axis.axisUnit, columnWidths: axis.columnWidths, rowHeights: axis.rowHeights,
    rowHeightSpans: axis.rowHeightSpans, columnWidthSpans: axis.columnWidthSpans,
    rowAutoHeightSpans: axis.rowAutoHeightSpans, rowAutoHeights: axis.rowAutoHeights,
    frozenRows: Math.max(0, Math.floor(finite(frozen.rows))),
    frozenCols: Math.max(0, Math.floor(finite(frozen.columns))),
    ...(finite(frozen.firstRow) > 0 ? { frozenFirstRow: Math.floor(finite(frozen.firstRow)) } : {}),
    ...(finite(frozen.firstColumn) > 0 ? { frozenFirstColumn: Math.floor(finite(frozen.firstColumn)) } : {}),
    showGridlines: raw.gridlines !== false,
    ...(typeof raw.gridlinesColor === 'string' ? { gridlinesColor: raw.gridlinesColor } : {}),
    hiddenRows: axis.hiddenRows,
    hiddenColumns: axis.hiddenColumns,
    rowHiddenSpans: axis.rowHiddenSpans,
    columnHiddenSpans: axis.columnHiddenSpans,
    autoFilter,
    ...(sortInfo ? { sortInfo } : {}),
    ...(legacySortHint ? { legacySortHint } : {}),
    ...(legacyQueryTables.length ? { legacyQueryTables } : {}),
    dataValidations,
    conditionalFormats,
    rangeProtectionRules,
    worksheetProtection,
    ...(raw.nativeEditableRanges === undefined ? {} : { nativeEditableRanges: normalizeNativeEditableRanges(raw.nativeEditableRanges) }),
    ...(raw.nativeProtection == null ? {} : { nativeProtection: normalizeNativeSheetProtection(raw.nativeProtection) }),
    ...(cellNotes === undefined ? {} : { cellNotes }),
    ...(cellThreads === undefined ? {} : { cellThreads }),
    defaultColumnWidth: axis.defaultColumnWidth, defaultRowHeight: axis.defaultRowHeight, defaultRowAutoHeight: axis.defaultRowAutoHeight,
    rowCount: Math.max(rowCount, axis.rowExtent, finite(dimensions.lastRow, -1) + 1, autoFilter ? autoFilter.range.endRow + 1 : 0, (sortInfo?.range.endRow ?? -1) + 1,
      Math.max(0, Math.floor(finite(frozen.firstRow) + finite(frozen.rows))) + 1),
    columnCount: Math.max(columnCount, axis.columnExtent, finite(dimensions.lastCol, -1) + 1, autoFilter ? autoFilter.range.endCol + 1 : 0, (sortInfo?.range.endCol ?? -1) + 1,
      Math.max(0, Math.floor(finite(frozen.firstColumn) + finite(frozen.columns))) + 1),
    zoom: positive(raw.zoom, 100) / 100,
    ...(typeof raw.tabColor === 'string' && /^#[0-9a-f]{6}$/i.test(raw.tabColor) ? { tabColor: raw.tabColor } : {}),
    metadata: { source: sheetSource, ...(text(raw.visible).toLowerCase() === 'veryhidden' ? { hiddenState: 'veryHidden' } : {}),
      ...(raw.nativeTabColor ? { nativeTabColor: record(raw.nativeTabColor) } : {}),
      ...(typeof axisSource.nativeSheetViews === 'string' ? { nativeSheetViews: axisSource.nativeSheetViews } : {}),
      axisDimensions: { sourceUnit: axis.compatibility, valuesKeptForLegacyView: axis.compatibility === 'legacyUnspecified' } },
  }
  const spreadsheetMl = record(axisSource.spreadsheetMl), nativeStyles = record(axisSource.nativeAxisStyles)
  if (spreadsheetMl.defaultStyle != null) normalized.defaultStyle = normalizeSheetStyleInput(record(spreadsheetMl.defaultStyle))
  for (const [source, key, limit] of [['rowStyles', 'rowStyleSpans', 1_048_576], ['columnStyles', 'columnStyleSpans', 16_384]] as const) {
    const native = spreadsheetMl[source] === undefined
    const spans = native ? nativeStyles[source] : spreadsheetMl[source]
    if (spans === undefined) continue
    if (!Array.isArray(spans)) throw new TypeError('导入的行列样式来源必须是数组。')
    normalized[key] = canonicalSheetAxisSpans(spans.map(input => {
      const entry = record(input)
      const { start, end } = entry
      if (typeof start !== 'number' || typeof end !== 'number' || !Number.isSafeInteger(start) || !Number.isSafeInteger(end)
        || start < 0 || start > end || end >= limit) throw new RangeError('导入的行列样式坐标无效。')
      const value = native ? normalizeParsedCellStyle(record(entry.value), true) : normalizeSheetStyleInput(record(entry.value))
      return { start, end, value }
    }))
  }
  const xmlData = record(axisSource.xmlData)
  if (xmlData.version === 1) {
    if (!Number.isSafeInteger(xmlData.rows) || !Number.isSafeInteger(xmlData.columns)
      || Number(xmlData.rows) < 1 || Number(xmlData.columns) < 1 || Number(xmlData.rows) * Number(xmlData.columns) > 250_000
      || typeof xmlData.source !== 'string') throw new TypeError('XML 数据来源或范围无效。')
    normalized.metadata = { ...normalized.metadata, xmlDataExtent: { rows: xmlData.rows, columns: xmlData.columns }, xmlDataSource: xmlData.source }
  }
  const xmlDataImports = axisSource.xmlDataImports ?? (axisSource.xmlDataImport ? [axisSource.xmlDataImport] : [])
  if (!Array.isArray(xmlDataImports) || xmlDataImports.length > 4096) throw new TypeError('XML 数据导入来源列表无效。')
  let xmlSourceBytes = 0
  for (const entry of xmlDataImports) {
    const xmlDataImport = record(entry)
    const range = record(xmlDataImport.range)
    if (xmlDataImport.version !== 1 || typeof xmlDataImport.source !== 'string' || !xmlDataImport.source || xmlDataImport.source.length > 16 * 1024 * 1024
      || ![range.startRow, range.endRow, range.startCol, range.endCol].every(Number.isSafeInteger)
      || Number(range.startRow) < 0 || Number(range.startCol) < 0 || Number(range.endRow) >= 1_048_576 || Number(range.endCol) >= 16_384
      || Number(range.startRow) > Number(range.endRow) || Number(range.startCol) > Number(range.endCol)
      || (Number(range.endRow) - Number(range.startRow) + 1) * (Number(range.endCol) - Number(range.startCol) + 1) > 250_000) {
      throw new TypeError('XML 数据导入来源无效。')
    }
    xmlSourceBytes += xmlDataImport.source.length * 3
    if (xmlSourceBytes > 64 * 1024 * 1024) throw new TypeError('XML 数据导入来源超过保存预算。')
  }
  if (xmlDataImports.length) {
    normalized.metadata = { ...normalized.metadata, xmlDataImport: cloneModel(xmlDataImports.at(-1)), xmlDataImports: cloneModel(xmlDataImports) }
  }
  applyImportedSheetShapes(normalized, raw.shapes)
  applyImportedWorkbookImages(normalized, raw.images, raw.backgroundImage)
  applyImportedNativeDrawingAnchors(normalized, raw.nativeDrawingAnchors)
  applyImportedShapeDrawingState(normalized, raw.drawingState)
  const outlineImport = applySheetOutlineImport(normalized, raw)
  const filterExtension = record(record(raw.sourceAxisDimensions).projectAutoFilterExtension)
  const axesExtension = record(record(raw.sourceAxisDimensions).projectAxisExtension)
  if (autoFilter && raw.sourceAutoFilter && filterExtension.restored !== true) {
    // Standard XLSX has one hidden bit for multiple causes. Criteria identify
    // failed rows; exact project geometry retains manual overlaps separately.
    // Defer until all sheets, names and the date system exist. A color rule can
    // depend on inherited styles or a conditional formula in another sheet.
    reconcileFilters.push(workbook => {
      if (!workbook.sheets.includes(normalized)) return
      const filteredRows = new Set(refreshAutoFilter(normalized, workbook))
      if (axesExtension.restored !== true && !(outlineImport.nativeSource && outlineImport.hiddenReasonsExact)) normalized.hiddenRows = normalized.hiddenRows?.filter(row => !filteredRows.has(row))
      reconcileSheetOutlineImportedVisibility(normalized, outlineImport, [...filteredRows])
    })
  }
  return normalized
}


function isImportedPivotScalar(value: unknown): value is CellScalar {
  return value === null || typeof value === 'string' || typeof value === 'boolean' || typeof value === 'number' && Number.isFinite(value)
}

function importedPivotShowDataAs(value: unknown, pivot: PivotTableModel): PivotShowDataAsInfo | undefined {
  const raw = record(value), rule = PIVOT_SHOW_DATA_AS_RULES.find(rule => rule.type === raw.type)
  if (!rule || rule.type === 'normal') return undefined
  if (!rule.requiresParameters) return { type: rule.type, baseFieldId: '', baseItem: '' }
  if (typeof raw.baseFieldId !== 'string' || !getPivotShowDataAsBaseFieldIds(pivot, rule.type).includes(raw.baseFieldId)) return undefined
  const base = { type: rule.type, baseFieldId: raw.baseFieldId, baseItem: '' }
  if (rule.baseItemMode === 'none') return base
  if (rule.baseItemMode === 'item-or-relative' && (raw.baseItemType === 'previous' || raw.baseItemType === 'next')) {
    return { ...base, baseItemType: raw.baseItemType }
  }
  if (typeof raw.baseItem !== 'string' || !raw.baseItem.length) return undefined
  if (raw.baseItemValue !== undefined && (!isImportedPivotScalar(raw.baseItemValue) || pivotShowDataAsItemKey(raw.baseItemValue) !== raw.baseItem)) return undefined
  return { ...base, baseItem: raw.baseItem, ...(raw.baseItemValue === undefined ? {} : { baseItemValue: raw.baseItemValue }) }
}

function normalizePivotTables(value: unknown, sheets: SpreadsheetSheet[], unitId: string): PivotTableModel[] {
  const sheetIdByName = new Map(sheets.map(sheet => [sheet.name, sheet.id]))
  return array(value).flatMap((value, index): PivotTableModel[] => {
    const raw = record(value)
    const source = record(raw.source)
    const anchor = record(raw.anchor)
    const sourceSheetId = sheetIdByName.get(text(source.sheetName))
    const targetSheetId = sheetIdByName.get(text(anchor.subUnitId))
    if (!sourceSheetId || !targetSheetId) return []

    const sourceRange = record(source.range)
    const outputRange = record(raw.outputRange)
    const startRow = finite(sourceRange.startRow, -1)
    const startCol = finite(sourceRange.startCol, -1)
    const endRow = finite(sourceRange.endRow, -1)
    const endCol = finite(sourceRange.endCol, -1)
    const outputStartRow = finite(outputRange.startRow, -1)
    const outputStartCol = finite(outputRange.startCol, -1)
    const outputEndRow = finite(outputRange.endRow, -1)
    const outputEndCol = finite(outputRange.endCol, -1)
    if (startRow < 0 || startCol < 0 || endRow < startRow || endCol < startCol || outputStartRow < 0 || outputStartCol < 0 || outputEndRow < outputStartRow || outputEndCol < outputStartCol) return []

    const reportAuthor = record(raw.author)
    const nativeFields = array(raw.fields)
    const sourceNames = new Map(nativeFields.map(value => { const field = record(value); return [field.sourceColumn, field.name] }))
    const sourceRules = new Map<string, unknown>()
    const fields = array(reportAuthor.fields ?? raw.fields).flatMap((fieldValue): PivotTableModel['fields'] => {
      const field = record(fieldValue)
      const area = field.area
      if (area !== 'row' && area !== 'column' && area !== 'filter' && area !== 'value' && area !== 'hidden') return []
      const aggregation = field.aggregation
      const numberGroup = record(field.numberGroup), start = finite(numberGroup.start, NaN), end = finite(numberGroup.end, NaN), interval = finite(numberGroup.interval, NaN)
      const dateGroupType = field.dateGroupType
      const manualGroups = array(field.manualGroups).flatMap(value => {
        const group = record(value), name = text(group.name), members = array(group.members)
        return name && members.length >= 2 && members.every(isImportedPivotScalar) ? [{ name, members }] : []
      })
      const id = text(field.id)
      if (area === 'value' && field.showDataAs) sourceRules.set(id, field.showDataAs)
      return [{
        ...readPivotFieldAuthorState(field),
        id, sourceFieldId: text(field.sourceFieldId, String(finite(field.sourceColumn) - startCol)), sourceColumn: finite(field.sourceColumn),
        name: text(sourceNames.get(field.sourceColumn), text(field.name)), area, position: finite(field.position),
        ...(typeof field.displayName === 'string' ? { displayName: field.displayName } : {}),
        ...(aggregation === 'average' || aggregation === 'count' || aggregation === 'countNums' || aggregation === 'max' || aggregation === 'min' || aggregation === 'product' || aggregation === 'stdDev' || aggregation === 'stdDevp' || aggregation === 'sum' || aggregation === 'var' || aggregation === 'varp' ? { aggregation } : {}),
        ...(end > start && interval > 0 ? { numberGroup: { start, end, interval } } : {}),
        ...(dateGroupType === 'year' || dateGroupType === 'quarter' || dateGroupType === 'month' || dateGroupType === 'day' ? { dateGroupType } : {}),
        ...(manualGroups.length ? { manualGroups } : {}),
      }]
    })
    const options = record(reportAuthor.options ?? raw.options)
    const dateGroupingMode = reportAuthor.dateGroupingMode ?? raw.dateGroupingMode
    const collapseInfo = reportAuthor.collapseInfo ?? raw.collapseInfo
    const pivot: PivotTableModel = {
      id: text(raw.id, `pivot-${index + 1}`),
      ...(text(raw.name) ? { name: text(raw.name) } : {}),
      ...(text(raw.pivotCacheId || source.pivotCacheId) ? { pivotCacheId: text(raw.pivotCacheId || source.pivotCacheId) } : {}),
      source: { unitId, subUnitId: sourceSheetId, sheetName: text(source.sheetName), range: { startRow, startCol, endRow, endCol },
        ...(typeof source.pivotCacheId === 'string' && source.pivotCacheId.length ? { pivotCacheId: source.pivotCacheId } : {}) },
      anchor: { unitId, subUnitId: targetSheetId, row: outputStartRow, col: outputStartCol },
      outputRange: { startRow: outputStartRow, startCol: outputStartCol, endRow: outputEndRow, endCol: outputEndCol },
      fields,
      options: {
        repeatRowLabels: options.repeatRowLabels === true,
        ...(typeof options.repeatColLabels === 'boolean' ? { repeatColLabels: options.repeatColLabels } : {}),
        ...(options.rowSubtotalPosition === 'top' || options.rowSubtotalPosition === 'bottom' ? { rowSubtotalPosition: options.rowSubtotalPosition } : {}),
        ...(typeof options.pageWrap === 'number' && Number.isSafeInteger(options.pageWrap) && options.pageWrap >= 1 && options.pageWrap <= 1_048_576 ? { pageWrap: options.pageWrap } : {}),
        ...(typeof options.pageOverThenDown === 'boolean' ? { pageOverThenDown: options.pageOverThenDown } : {}),
        showRowGrandTotal: options.showRowGrandTotal !== false,
        showColGrandTotal: options.showColGrandTotal !== false,
        showRowSubtotals: options.showRowSubtotals !== false,
        showColSubtotals: options.showColSubtotals !== false,
        ...(options.allowMultipleFilters === true ? { allowMultipleFilters: true } : {}),
        valuePosition: options.valuePosition === 'row' ? 'row' : options.valuePosition === 'none' ? 'none' : 'column',
        ...(options.layout === 'compact' || options.layout === 'outline' || options.layout === 'tabular' ? { layout: options.layout } : {}),
        ...(typeof options.valueIndex === 'number' && Number.isSafeInteger(options.valueIndex) && options.valueIndex >= 0 ? { valueIndex: options.valueIndex } : {}),
      },
      revision: finite(reportAuthor.revision ?? raw.revision),
    }
    if (dateGroupingMode === 'derived' || dateGroupingMode === 'excelLike') pivot.dateGroupingMode = dateGroupingMode
    if (collapseInfo !== undefined) pivot.collapseInfo = normalizePivotCollapseInfo(pivot, collapseInfo)
    for (const field of fields) {
      const rule = sourceRules.has(field.id) ? importedPivotShowDataAs(sourceRules.get(field.id), pivot) : undefined
      if (rule) field.showDataAs = rule
    }
    const axisOutput = normalizePivotAxisOutput(raw.axisOutput, pivot)
    if (axisOutput) pivot.axisOutput = axisOutput
    return [pivot]
  })
}

function normalizeTables(value: unknown, sheets: SpreadsheetSheet[], sourceBudget: WorkbookTableThemeSourceBudget): SheetTableModel[] {
  const positiveId = (value: unknown): number | undefined => typeof value === 'number' && Number.isSafeInteger(value) && value > 0 && value <= 0xffff_ffff ? value : undefined
  const optionalText = (raw: Record<string, unknown>, key: string): string | null | undefined => {
    const value = raw[key]
    if (value !== undefined && value !== null && typeof value !== 'string') throw new TypeError(`TABLE_SOURCE_INVALID: ${key} 必须是文本或空值。`)
    return value
  }
  const optionalBoolean = (raw: Record<string, unknown>, key: string): boolean | undefined => {
    const value = raw[key]
    if (value !== undefined && typeof value !== 'boolean') throw new TypeError(`TABLE_SOURCE_INVALID: ${key} 必须是布尔值。`)
    return value
  }
  return array(value).flatMap((entry): SheetTableModel[] => {
    const raw = record(entry)
    const sheet = sheets[finite(raw.sheetIndex)] ?? sheets.find(candidate => candidate.name === text(raw.sheetName))
    const rangeValue = record(raw.range)
    const range = {
      startRow: finite(rangeValue.startRow), startCol: finite(rangeValue.startCol),
      endRow: finite(rangeValue.endRow), endCol: finite(rangeValue.endCol),
    }
    const columns = array(raw.columns).flatMap((column, index) => {
      const item = record(column)
      const name = text(item.name)
      const officeColumnId = positiveId(item.officeColumnId)
      return name ? [{ id: text(item.id) || `${text(raw.id)}-column-${index + 1}`, name, ...(officeColumnId ? { officeColumnId } : {}),
        ...(item.formula !== undefined ? { formula: optionalText(item, 'formula') } : {}),
        ...(item.formulaIsArray !== undefined ? { formulaIsArray: optionalBoolean(item, 'formulaIsArray') } : {}),
        ...(item.totalsRowFormula !== undefined ? { totalsRowFormula: optionalText(item, 'totalsRowFormula') } : {}),
        ...(item.totalsRowFormulaIsArray !== undefined ? { totalsRowFormulaIsArray: optionalBoolean(item, 'totalsRowFormulaIsArray') } : {}),
        ...(item.totalsRowFunction !== undefined ? { totalsRowFunction: optionalText(item, 'totalsRowFunction') } : {}),
        ...(item.totalsRowLabel !== undefined ? { totalsRowLabel: optionalText(item, 'totalsRowLabel') } : {}),
        ...(item.showFilterButton !== undefined ? { showFilterButton: optionalBoolean(item, 'showFilterButton') } : {}),
        ...(item.publicSource !== undefined ? { publicSource: normalizeSheetTableColumnPublicSource(item.publicSource) } : {}),
      }] : []
    })
    if (!sheet || range.endCol < range.startCol || range.endRow < range.startRow || !text(raw.name) || !columns.length) {
      if (raw.totalsRowSource !== undefined) throw new TypeError('TABLE_TOTALS_SOURCE_INVALID: 不可丢弃没有有效表格归属的隐藏作者内容。')
      return []
    }
    const source = record(raw.officeSource)
    let officeSource: SheetTableModel['officeSource']
    if (raw.officeSource !== undefined && raw.officeSource !== null) {
      if (typeof source.partName !== 'string' || !source.partName || typeof source.xml !== 'string' || !source.xml) throw new TypeError('TABLE_SOURCE_INVALID: 结构化表格来源无效。')
      const bytes = conditionalFormatUtf8Size(source.xml, 16 * 1024 * 1024)
      if (bytes > 16 * 1024 * 1024 || sourceBudget.bytes + bytes > 64 * 1024 * 1024) throw new RangeError('TABLE_SOURCE_LIMIT: 结构化表格来源超过字节预算。')
      sourceBudget.bytes += bytes
      officeSource = { partName: source.partName, xml: source.xml }
      if (source.differentialFormatsXml !== undefined) {
        if (!source.differentialFormatsXml || typeof source.differentialFormatsXml !== 'object' || Array.isArray(source.differentialFormatsXml)) throw new TypeError('TABLE_SOURCE_INVALID: 差异格式资源无效。')
        const entries = Object.entries(source.differentialFormatsXml)
        if (entries.length > 65_536) throw new RangeError('TABLE_SOURCE_LIMIT: 差异格式数量超过预算。')
        const formats: Record<string, string> = {}
        for (const [id, xml] of entries) {
          if (!/^(0|[1-9]\d*)$/.test(id) || Number(id) > 0xffff_ffff || typeof xml !== 'string' || !xml) throw new TypeError('TABLE_SOURCE_INVALID: 差异格式来源无效。')
          const bytes = conditionalFormatUtf8Size(xml, 16 * 1024 * 1024)
          if (bytes > 16 * 1024 * 1024 || sourceBudget.bytes + bytes > 64 * 1024 * 1024) throw new RangeError('TABLE_SOURCE_LIMIT: 差异格式超过字节预算。')
          sourceBudget.bytes += bytes
          formats[id] = xml
        }
        officeSource.differentialFormatsXml = formats
      }
      if (source.themeXml !== undefined && source.themeXml !== null) {
        if (typeof source.themeXml !== 'string' || !source.themeXml) throw new TypeError('TABLE_SOURCE_INVALID: 来源主题无效。')
        const bytes = conditionalFormatUtf8Size(source.themeXml, 16 * 1024 * 1024)
        if (bytes > 16 * 1024 * 1024 || sourceBudget.bytes + bytes > 64 * 1024 * 1024) throw new RangeError('TABLE_SOURCE_LIMIT: 来源主题超过字节预算。')
        sourceBudget.bytes += bytes
        officeSource.themeXml = source.themeXml
      }
      if (source.indexedColors !== undefined && source.indexedColors !== null) {
        if (!Array.isArray(source.indexedColors) || source.indexedColors.length > 256 || source.indexedColors.some(color => typeof color !== 'string' || !/^(?:[0-9a-f]{6}|[0-9a-f]{8})$/i.test(color))) throw new TypeError('TABLE_SOURCE_INVALID: 来源调色板无效。')
        officeSource.indexedColors = source.indexedColors.slice()
      }
    }
    const officeTableId = positiveId(raw.officeTableId), officeSheetId = positiveId(raw.officeSheetId)
    const nativeStyleSource = raw.nativeStyleSource === undefined ? undefined : normalizeWorkbookNativeTableTheme(raw.nativeStyleSource, sourceBudget)
    let sortInfo: SheetTableModel['sortInfo']
    if (raw.sortInfo !== undefined) {
      const sort = record(raw.sortInfo)
      if (!Array.isArray(sort.criteria) || sort.criteria.length > 64 || sort.locale !== undefined && (typeof sort.locale !== 'string' || !sort.locale || sort.locale.length > 256)) throw new TypeError('TABLE_SOURCE_INVALID: 表格排序状态无效。')
      const seen = new Set<string>()
      const criteria = Array.from<unknown, NonNullable<SheetTableModel['sortInfo']>['criteria'][number]>(sort.criteria, item => {
        const criterion = record(item)
        const by = normalizeSheetSortPredicate(criterion.by)
        if (typeof criterion.columnId !== 'string' || !columns.some(column => column.id === criterion.columnId)
          || criterion.direction !== 'ascending' && criterion.direction !== 'descending') throw new TypeError('TABLE_SOURCE_INVALID: 表格排序列无效。')
        const identity = sheetSortLevelKey(criterion.columnId, by)
        if (seen.has(identity)) throw new TypeError('TABLE_SOURCE_INVALID: 表格排序条件重复。')
        seen.add(identity)
        return { columnId: criterion.columnId, direction: criterion.direction, ...(by ? { by } : {}) }
      })
      sortInfo = { criteria, ...(typeof sort.locale === 'string' ? { locale: sort.locale } : {}) }
    }
    const table: SheetTableModel = {
      id: text(raw.id) || text(raw.name), name: text(raw.name), sheetId: sheet.id, range, columns,
      ...(raw.meta === undefined ? {} : { meta: normalizeSheetTableMeta(raw.meta) }),
      showHeaderRow: raw.showHeaderRow !== false, showTotalsRow: raw.showTotalsRow === true,
      ...(raw.showAutoFilter !== undefined ? { showAutoFilter: optionalBoolean(raw, 'showAutoFilter') } : {}),
      ...(sortInfo ? { sortInfo } : {}),
      styleName: text(raw.styleName) || 'TableStyleMedium2',
      ...(raw.styleDefinition !== undefined ? { styleDefinition: normalizeSheetRangeThemeStyle(raw.styleDefinition) } : {}),
      ...(nativeStyleSource ? { nativeStyleSource } : {}),
      ...(raw.showFirstColumn !== undefined ? { showFirstColumn: optionalBoolean(raw, 'showFirstColumn') } : {}),
      ...(raw.showLastColumn !== undefined ? { showLastColumn: optionalBoolean(raw, 'showLastColumn') } : {}),
      ...(raw.showRowStripes !== undefined ? { showRowStripes: optionalBoolean(raw, 'showRowStripes') } : {}),
      ...(raw.showColumnStripes !== undefined ? { showColumnStripes: optionalBoolean(raw, 'showColumnStripes') } : {}),
      ...(raw.autoFilter === null ? { autoFilter: null } : raw.autoFilter !== undefined ? { autoFilter: normalizeWorkbookAutoFilter(raw.autoFilter, { hasHeader: raw.showHeaderRow !== false, allowEmpty: true }) } : {}),
      ...(officeTableId ? { officeTableId } : {}), ...(officeSheetId ? { officeSheetId } : {}), ...(officeSource ? { officeSource } : {}),
    }
    if (raw.totalsRowSource !== undefined) table.totalsRowSource = normalizeSheetTableTotalsRowSource(raw.totalsRowSource, table)
    return [table]
  })
}

export function normalizeWorkbook(envelope: ParseEnvelope, fallbackUnitId?: string): WorkbookModel {
  const data = envelope.payload.data
  assertWorkbookConditionalFormatBudget(data.sheets)
  const formulaCalendarSource = normalizeWorkbookFormulaCalendarSource(data.formulaCalendarSource)
  const id = text(data.embeddedUnitId, fallbackUnitId ?? crypto.randomUUID())
  const reconcileFilters: Array<(workbook: WorkbookModel) => void> = []
  const sheets = array(data.sheets).map((sheet, index) => normalizeSheet(sheet, index, id, reconcileFilters))
  const nativeThreadPeople = normalizeNativeThreadPeople(data.nativeThreadPeople)
  assertWorkbookCellThreadBudget(sheets, nativeThreadPeople)
  const localNames = restoreNativeSheetEmbedTabs(sheets, array(data.localDefinedNames), data.nativeEmbeddingAnchors)
  assertWorkbookConditionalFormatBudget(sheets)
  const pivotTables = normalizePivotTables(data.pivotTables, sheets, id)
  const chartImport = normalizeWorkbookCharts(data.sheets, sheets, pivotTables, (source, native) => {
    const author = record(source), authorSource = record(author.source)
    const sourceRange = record(authorSource.range)
    if (authorSource.sheetName !== native.source.sheetName || !['startRow', 'startCol', 'endRow', 'endCol'].every(key => {
      const coordinate = key as keyof typeof native.source.range
      return sourceRange[coordinate] === native.source.range[coordinate]
    })) return undefined
    const sourceSheet = sheets.find(sheet => sheet.id === native.source.subUnitId)
    const helperSheet = sheets.find(sheet => sheet.id === native.anchor.subUnitId)
    if (!sourceSheet || !helperSheet) return undefined
    return normalizePivotTables([{ ...author, pivotCacheId: native.pivotCacheId,
      source: { ...native.source, subUnitId: sourceSheet.name }, anchor: { ...native.anchor, subUnitId: helperSheet.name },
      outputRange: native.outputRange,
    }], sheets, id)[0]
  })
  if (!sheets.length) throw new Error('解析结果不包含工作表，未用空白工作簿替代原文件')
  sheets.push(...chartImport.nativeDataHelpers ?? [])
  const themeSourceBudget = { bytes: 0 }, tables = normalizeTables(data.tables, sheets, themeSourceBudget)
  const rangeThemes = normalizeWorkbookTableThemes(data.rangeThemes, data.rangeThemeOrder)
  const nativeTableThemes = normalizeWorkbookNativeTableThemes(data.nativeTableThemes, themeSourceBudget)
  const workbook: WorkbookModel = {
    ...(data.externalLinks === undefined ? {} : { externalLinks: normalizeWorkbookExternalLinks(data.externalLinks) }),
    ...(data.nativeProtection === undefined ? {} : { nativeProtection: normalizeNativeWorkbookProtection(data.nativeProtection) }),
    id, kind: 'workbook', name: envelope.fileName, sheets,
    activeSheetId: sheets[finite(data.activeSheet)]?.id ?? sheets[0]!.id,
    date1904: data.date1904 === true, modified: false,
    calculationMode: data.calculationMode === 'manual' ? 'manual' : 'automatic',
    calculationSettings: normalizeWorkbookCalculationSettings(data.calculationSettings),
    ...(data.watermark === undefined ? {} : { watermark: normalizeSheetWatermark(data.watermark) }),
    ...(data.defaultStyle !== undefined ? { defaultStyle: normalizeSheetStyleInput(record(data.defaultStyle)) }
      : data.nativeWorkbookDefaultStyle !== undefined ? { defaultStyle: normalizeParsedCellStyle(record(data.nativeWorkbookDefaultStyle), true) }
      : data.defaultFont !== undefined ? { defaultStyle: normalizeSheetStyleInput({ font: record(data.defaultFont) }) } : {}),
    pivotTables,
    tables,
    ...(rangeThemes ? { rangeThemes } : {}), ...(nativeTableThemes ? { nativeTableThemes } : {}),
    charts: chartImport.charts,
    metadata: {
      format: envelope.format, parserVersion: envelope.parserVersion,
      ...(nativeThreadPeople.length ? { nativeThreadPeople } : {}),
      ...(Array.isArray(data.unboundSlicerSources) && data.unboundSlicerSources.length
        ? { unboundSlicerSources: data.unboundSlicerSources } : {}),
      ...(data.nativeCellMetadata === undefined ? {} : { nativeCellMetadata: normalizeNativeCellMetadataCatalog(data.nativeCellMetadata) }),
      ...(data.nativeWorkbookViews === undefined ? {} : { nativeWorkbookViews: bindImportedWorkbookViews(data.nativeWorkbookViews, sheets) }),
      ...(data.nativeWorkbookRevisions === undefined ? {} : {
        nativeWorkbookRevisions: bindImportedWorkbookRevisions(data.nativeWorkbookRevisions, sheets, normalizeParsedCellStyle),
      }),
      ...(typeof data.spreadsheetMlSource === 'string' ? { spreadsheetMlSource: data.spreadsheetMlSource } : {}),
      definedNames: array(data.definedNames), localDefinedNames: localNames,
      properties: record(data.properties), structureProtected: data.structureProtected, textTruncated: data.textTruncated,
      ...(data.calculationSource ? { nativeCalculationSource: cloneModel(data.calculationSource) } : {}),
      ...(chartImport.unresolved.length ? { unresolvedOfficeCharts: chartImport.unresolved } : {}),
    },
  }
  const styleImport = importSlicerStyleResources(data)
  applyImportedWorkbookPrintSettings(workbook, data.printSettings, array(data.sheets))
  if (styleImport.slicerStyles) workbook.slicerStyles = styleImport.slicerStyles
  if (styleImport.timelineStyles) workbook.timelineStyles = styleImport.timelineStyles
  if (styleImport.metadata) Object.assign(workbook.metadata!, styleImport.metadata)
  hydrateSheetTableTotalsStyleDependencies(workbook, true)
  applyWorkbookFormulaCalendarSource(workbook, data.sheets, data.tables, formulaCalendarSource)
  importNativeSlicerControls(workbook, data.nativeSlicers)
  normalizeSlicerCaches(workbook)
  for (const reconcile of reconcileFilters) reconcile(workbook)
  rebindImportedShapeChartOwners(workbook, data.sheets)
  for (const { sheetId, reportId } of chartImport.ownedPivotHelpers ?? []) {
    if (workbook.activeSheetId === sheetId || workbook.tables?.some(table => table.sheetId === sheetId)
      || workbook.pivotTables?.some(report => report.id !== reportId && (report.anchor.subUnitId === sheetId || report.source.subUnitId === sheetId))
      || workbook.charts?.some(chart => chart.pivotTableId === reportId || chart.sheetId === sheetId || chart.source.sheetId === sheetId)) continue
    workbook.sheets = workbook.sheets.filter(sheet => sheet.id !== sheetId)
    workbook.pivotTables = workbook.pivotTables?.filter(report => report.id !== reportId)
  }
  for (const sheetId of chartImport.pivotProjectionHelpers ?? []) {
    if (workbook.activeSheetId === sheetId || workbook.tables?.some(table => table.sheetId === sheetId)
      || workbook.pivotTables?.some(report => report.anchor.subUnitId === sheetId || report.source.subUnitId === sheetId)
      || workbook.charts?.some(chart => chart.sheetId === sheetId || chart.source.sheetId === sheetId)) continue
    workbook.sheets = workbook.sheets.filter(sheet => sheet.id !== sheetId)
  }
  bindNativePivotOutputCells(workbook)
  initializeWorkbookDrawingStates(workbook)
  hydrateNativeSheetOfficeEmbeds(workbook, child => child.model === 'spreadsheet' ? normalizeWorkbook(child) : normalizeDocument(child))
  return workbook
}
