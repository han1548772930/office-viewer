import { SheetPasteModes } from '../../domain/sheet-clipboard-modes.ts'
import { createCell, defaultCellStyle, type CellScalar, type CellStyle, type SpreadsheetCell, type WorkbookModel } from '../../domain/model.ts'
import { inferSheetCellValueType, isForcedSheetCellValueType, normalizeSheetCellValueType } from '../../domain/sheet-cell-value.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { applyExcelCellView, sheetViewCellStylePatch, toExcelCellView } from '../../services/excelViewAdapter.ts'
import { translateFormulaReferenceAreas } from '../formula/formula-reference-areas.ts'
import { formulaCellUsesCalendar, rewriteFormulaImportCell } from '../formula/formula-import-context.ts'
import { chartSourceDateDelta, remapChartSourceDateCell } from '../charts/chart-source-import-dates.ts'
import { editSheetCellText } from './sheet-cell-edit.ts'
import { clearSheetCellRichTextFonts, sheetCellRichTextRunView } from './sheet-cell-rich-text-style.ts'
import { formatSheetValue, isSheetTextNumberFormat } from './sheet-number-format.ts'
import type { SheetPasteMode } from './sheet-paste.ts'
import { explicitSheetCellStyle, isDefaultSheetCellStyle } from './sheet-style-region.ts'
import { copySheetCellImage } from '../sheet-images/sheet-image-model.ts'
import { copySheetCellBodyImages } from '../sheet-images/sheet-image-public.ts'
import { decodeSheetImageDataUrl } from '../sheet-images/sheet-image-bytes.ts'
import { readFormulaPresentation, formulaPresentationImage } from '../formula/formula-presentation.ts'
import { clearFormulaSpillCell, readFormulaSpill, readFormulaSpillOwner } from '../formula/formula-spill.ts'
import type { SheetClipboardSpillProjection } from './sheet-formula-clipboard.ts'
import { isNativeArrayFormula } from '../formula/formula-fixed-array.ts'
import { mapSparklineReferences } from '../sparkline/sparkline-references.ts'

export interface SheetClipboardCellOptions extends SheetClipboardSpillProjection {
  rowDelta: number
  columnDelta: number
  externalFormat?: 'text' | 'html'
  date1904: WorkbookModel['date1904']
  sourceDate1904?: boolean
  region?: string
  preserveFormulaReferences?: boolean
  /** A cut moves the author sources and range rule together; a copied effective theme must not become direct formatting. */
  preserveRangeThemeSource?: boolean
  contentOnly?: boolean
  sourceIsVirtual?: boolean
  targetStyle?: CellStyle
  targetHasInheritedStyle?: boolean
}

function presentation(value: CellScalar, cell: SpreadsheetCell, options: SheetClipboardCellOptions): string {
  return formatSheetValue(value, cell.style.numberFormat, options.date1904, options.region) ?? (value === null ? '' : String(value))
}

function invalidateContentMetadata(cell: SpreadsheetCell, preserveNativeMetadata = false): void {
  if (cell.metadata) {
    delete cell.metadata.formulaError; delete cell.metadata.publicBody; delete cell.metadata.sheetImagePublicDrawingId
    delete cell.metadata.publicSharedFormulaId
    delete cell.metadata.clipboardHtml; delete cell.metadata.clipboardHtmlOriginal
    delete cell.metadata.officeCellBodySource; delete cell.metadata.officeSheetCellImageProjection
    delete cell.metadata.formulaSpill; delete cell.metadata.formulaSpillBlocked; delete cell.metadata.formulaSpillOwner
    delete cell.metadata.formulaPresentation
    delete cell.metadata.officeCellMetadataOutput
    if (!preserveNativeMetadata) delete cell.metadata.nativeCellMetadata
  }
}

function copyNativeCellMetadata(target: SpreadsheetCell, source: SpreadsheetCell | undefined, external: boolean): void {
  const metadata = target.metadata ??= {}
  delete metadata.nativeCellMetadata; delete metadata.officeCellMetadataOutput; delete metadata.source
  if (!external && source?.metadata?.nativeCellMetadata) metadata.nativeCellMetadata = cloneModel(source.metadata.nativeCellMetadata)
}

export function finalizeSheetClipboardFormulaContent(cell: SpreadsheetCell, source: SpreadsheetCell | undefined,
  mode: Exclude<SheetPasteMode, 'columnWidths'>,
  options: Pick<SheetClipboardCellOptions, 'copiedSpillOwner' | 'sourceSpillAnchorIncluded' | 'preserveFormulaReferences'>): SpreadsheetCell {
  const owner = readFormulaSpillOwner(source), calculated = readFormulaPresentation(source)
  if (cell.metadata) {
    delete cell.metadata.formulaError; delete cell.metadata.formulaSpill; delete cell.metadata.formulaSpillBlocked
    delete cell.metadata.formulaSpillOwner; delete cell.metadata.formulaPresentation
  }
  if (cell.formula && options.preserveFormulaReferences) {
    const footprint = readFormulaSpill(source)
    if (footprint || calculated) cell.metadata = { ...cell.metadata,
      ...(footprint ? { formulaSpill: { ...footprint } } : {}),
      ...(calculated ? { formulaPresentation: cloneModel(calculated) } : {}) }
  }
  if (owner && mode !== SheetPasteModes.Values && options.copiedSpillOwner) {
    cell.metadata = { ...cell.metadata, formulaSpillOwner: { ...options.copiedSpillOwner },
      ...(calculated ? { formulaPresentation: cloneModel(calculated) } : {}) }
    return cell
  }
  if (owner && mode !== SheetPasteModes.Values && options.sourceSpillAnchorIncluded) return clearFormulaSpillCell(cell)
  if (calculated && !cell.formula) {
    if (calculated.kind === 'hyperlink') {
      cell.hyperlink = calculated.target
      if (cell.metadata) delete cell.metadata.hyperlinkTooltip
    }
    else {
      const image = formulaPresentationImage(calculated, crypto.randomUUID())
      if (/^data:/i.test(image.resource.source)) {
        const decoded = decodeSheetImageDataUrl(image.resource.source)
        image.resource = { ...image.resource, mimeType: decoded.header.mimeType,
          width: decoded.header.width, height: decoded.header.height, byteLength: decoded.bytes.byteLength }
      }
      cell.image = image
    }
  }
  return cell
}

function hasUniformSheetClipboardRun(cell: SpreadsheetCell): boolean {
  if (cell.image || cell.metadata?.publicBody || cell.richText?.length !== 1
    || typeof cell.value !== 'string' || /[\r\n]/.test(cell.value)) return false
  if (cell.richText[0]!.text !== cell.value) return false
  return Object.keys(clearSheetCellRichTextFonts(cell.richText).runs![0]!).every(key => key === 'text' || key === 'id')
}

function externalCell(source: SpreadsheetCell, target: SpreadsheetCell, options: SheetClipboardCellOptions): SpreadsheetCell {
  if (source.image || source.formula || typeof source.value !== 'string'
    || isForcedSheetCellValueType(source.dataType)) return cloneModel(source)
  const uniformRun = hasUniformSheetClipboardRun(source)
  if (source.richText?.length && !uniformRun) return cloneModel(source)
  const base = options.externalFormat === 'text' ? cloneModel(target) : cloneModel(source)
  if (options.externalFormat === 'html' && source.style.numberFormat === 'General' && isSheetTextNumberFormat(target.style.numberFormat)) {
    base.style.numberFormat = target.style.numberFormat
  }
  const baseView = toExcelCellView(base)
  const parsed = editSheetCellText(options.externalFormat === 'html' && uniformRun
    ? sheetCellRichTextRunView(baseView, source.richText![0]!) : baseView, source.value, options.date1904, options.region)
  return applyExcelCellView({ row: source.row, col: source.col }, { ...parsed, richText: null, hyperlink: source.hyperlink ?? null,
    authoredStyle: options.externalFormat === 'html' && uniformRun
      ? { ...parsed.authoredStyle, ...sheetViewCellStylePatch(parsed) } : parsed.authoredStyle,
    metadata: source.metadata ? cloneModel(source.metadata) : null }, undefined, { date1904: options.date1904, numberFormatLocale: options.region })
}

/** Domain cells keep extensions and explicit clearing independent of the UI view's undefined fallbacks. */
export function createSheetClipboardPastedCell(
  originalSource: SpreadsheetCell | undefined, originalTarget: SpreadsheetCell | undefined,
  position: { row: number; col: number }, mode: Exclude<SheetPasteMode, 'columnWidths'>, options: SheetClipboardCellOptions,
): SpreadsheetCell | undefined {
  const target = originalTarget ? cloneModel(originalTarget) : createCell(position.row, position.col, null)
  if (options.targetStyle) target.style = cloneModel(options.targetStyle)
  let source = originalSource && options.externalFormat ? externalCell(originalSource, target, options) : originalSource
  if (source && typeof source.value === 'number' && !options.externalFormat && options.sourceDate1904 !== undefined && options.sourceDate1904 !== options.date1904
    && mode !== SheetPasteModes.Formats && (mode === SheetPasteModes.Values || !source.formula) && formulaCellUsesCalendar(source)) {
    source = { ...source }
    remapChartSourceDateCell(source, chartSourceDateDelta(options.sourceDate1904, options.date1904), options.date1904, true)
  }
  if (mode === SheetPasteModes.Formulas && source?.formula) {
    target.formula = source.formula
    const marker = source.metadata?.chartDependencyFormulaSource
    target.metadata = { ...target.metadata }
    delete target.metadata.nativeFormula; delete target.metadata.unresolvedNativeFormula; delete target.metadata.tableCalculatedColumn
    if (isNativeArrayFormula(source) && !options.externalFormat) target.metadata.nativeFormula = cloneModel(source.metadata!.nativeFormula)
    if (source.metadata?.unresolvedNativeFormula && !options.externalFormat) target.metadata.unresolvedNativeFormula = cloneModel(source.metadata.unresolvedNativeFormula)
    copyNativeCellMetadata(target, source, !!options.externalFormat)
    if (marker && !options.externalFormat) target.metadata.chartDependencyFormulaSource = cloneModel(marker)
    else delete target.metadata.chartDependencyFormulaSource
    rewriteFormulaImportCell(target, options.externalFormat || options.preserveFormulaReferences ? source.formula
      : translateFormulaReferenceAreas(source.formula, options.rowDelta, options.columnDelta))
    target.value = null; target.display = target.formula; target.dataType = 'formula'; target.cachedDataType = null
    delete target.richText; delete target.sparkline; delete target.image; invalidateContentMetadata(target, true)
    return { ...finalizeSheetClipboardFormulaContent(target, source, mode, options), id: `${position.row}:${position.col}`, ...position }
  }
  if (mode === SheetPasteModes.Formulas && options.externalFormat && !originalTarget?.formula) return originalTarget ? cloneModel(originalTarget) : undefined
  if (mode === SheetPasteModes.Values || mode === SheetPasteModes.Formulas) {
    const value = source?.formula && options.externalFormat ? source.formula
      : (mode === SheetPasteModes.Formulas || originalTarget?.formula) && source?.richText && !source.formula
        ? source.richText.map(run => run.text).join('') || source.value : source?.value ?? null
    target.value = value; target.formula = null; target.cachedDataType = null
    target.dataType = source?.formula && !options.externalFormat ? source.cachedDataType ?? inferSheetCellValueType(value)
      : source?.formula ? 'text' : source?.dataType ?? inferSheetCellValueType(value)
    if (normalizeSheetCellValueType(target.dataType) === 'formula') target.dataType = inferSheetCellValueType(value)
    target.display = presentation(value, target, options)
    if (mode === SheetPasteModes.Values && source?.richText && !source.formula && !originalTarget?.formula
      && !hasUniformSheetClipboardRun(source)) target.richText = cloneModel(source.richText)
    else delete target.richText
    delete target.sparkline; invalidateContentMetadata(target)
    copyNativeCellMetadata(target, source, !!options.externalFormat)
    if (target.metadata) {
      delete target.metadata.nativeFormula; delete target.metadata.unresolvedNativeFormula; delete target.metadata.tableCalculatedColumn
    }
    if (mode === SheetPasteModes.Values && source?.image && !source.formula && !originalTarget?.formula) {
      target.image = cloneModel(source.image)
      if (source.metadata?.publicBody) target.metadata = { ...target.metadata, publicBody: cloneModel(source.metadata.publicBody),
        sheetImagePublicDrawingId: source.metadata.sheetImagePublicDrawingId ?? source.image.id }
      if (!options.preserveFormulaReferences) {
        if (target.metadata?.publicBody) copySheetCellBodyImages(target)
        else target.image = copySheetCellImage(target.image)
      }
    }
    else delete target.image
    return originalTarget || source && !options.sourceIsVirtual
      ? { ...finalizeSheetClipboardFormulaContent(target, source, mode, options), id: `${position.row}:${position.col}`, ...position } : undefined
  }
  if (options.preserveRangeThemeSource && mode === SheetPasteModes.All && !options.externalFormat && !options.contentOnly) {
    if (!source || options.sourceIsVirtual) return undefined
    const cell = cloneModel(source)
    if (cell.image && !options.preserveFormulaReferences) {
      if (cell.metadata?.publicBody) copySheetCellBodyImages(cell)
      else cell.image = copySheetCellImage(cell.image)
    }
    return { ...finalizeSheetClipboardFormulaContent(cell, source, mode, options), id: `${position.row}:${position.col}`, ...position }
  }
  if (options.sourceIsVirtual && source && !options.contentOnly && !options.targetHasInheritedStyle && isDefaultSheetCellStyle(source.style)
    && (mode === SheetPasteModes.All || !originalTarget)) return undefined
  if (mode === SheetPasteModes.Formats) {
    if (!source && !originalTarget) return undefined
    target.style = explicitSheetCellStyle(source?.style ?? defaultCellStyle())
    target.authoredStyle = cloneModel(target.style)
    target.richText = clearSheetCellRichTextFonts(target.richText).runs ?? undefined
    delete target.themeStyle
    delete target.authoredStyleReference; delete target.clearedStyleProperties
    if (!target.formula) target.display = presentation(target.value, target, options)
    return { ...target, id: `${position.row}:${position.col}`, ...position }
  }
  if (options.contentOnly) {
    const content = createSheetClipboardPastedCell(source, target, position, source?.formula ? 'formulas' : 'values', { ...options, sourceDate1904: undefined })
    if (content && !readFormulaPresentation(source)) {
      content.hyperlink = source?.hyperlink ?? null
      const tooltip = source?.metadata?.hyperlinkTooltip
      if (content.hyperlink && typeof tooltip === 'string') content.metadata = { ...content.metadata, hyperlinkTooltip: tooltip }
      else if (content.metadata) delete content.metadata.hyperlinkTooltip
    }
    return content
  }
  if (!source && (mode === SheetPasteModes.All || target.style.border === undefined)) return undefined
  const cell = source ? cloneModel(source) : createCell(position.row, position.col, null)
  if (cell.image && !options.preserveFormulaReferences) {
    if (cell.metadata?.publicBody) copySheetCellBodyImages(cell)
    else cell.image = copySheetCellImage(cell.image)
  }
  if (options.externalFormat === 'text') cell.style = cloneModel(target.style)
  else cell.style = explicitSheetCellStyle(cell.style)
  if (mode === SheetPasteModes.ExceptBorders) {
    cell.style.border = cloneModel(target.style.border ?? {})
  }
  // Pasted formatting keeps the source presentation even under different destination axis defaults.
  cell.authoredStyle = options.externalFormat === 'text' ? cloneModel(target.authoredStyle ?? target.style) : cloneModel(cell.style)
  if (options.externalFormat !== 'text') delete cell.themeStyle
  else cell.themeStyle = target.themeStyle
  if (options.externalFormat !== 'text') { delete cell.authoredStyleReference; delete cell.clearedStyleProperties }
  else { cell.authoredStyleReference = target.authoredStyleReference; cell.clearedStyleProperties = target.clearedStyleProperties }
  if (cell.formula && !options.preserveFormulaReferences) {
    rewriteFormulaImportCell(cell, options.externalFormat ? cell.formula : translateFormulaReferenceAreas(cell.formula, options.rowDelta, options.columnDelta))
    cell.value = null; cell.display = cell.formula; cell.dataType = 'formula'; cell.cachedDataType = null
    delete cell.richText; invalidateContentMetadata(cell, true)
  } else if (!cell.formula) cell.display = presentation(cell.value, cell, options)
  if (cell.sparkline && !options.preserveFormulaReferences && !options.externalFormat) cell.sparkline = mapSparklineReferences(cell.sparkline,
    text => translateFormulaReferenceAreas(text, options.rowDelta, options.columnDelta))
  return { ...finalizeSheetClipboardFormulaContent(cell, source, mode, options), id: `${position.row}:${position.col}`, ...position }
}
