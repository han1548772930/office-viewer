import type { SheetCellStylePatch, SheetCellStyleProperty, SheetStyleSource, SpreadsheetCell } from '../../domain/model.ts'
import type { ExcelCellView } from '../../services/excelViewAdapter.ts'

const heightProperties = new Set<SheetCellStyleProperty>(['font.family', 'font.size', 'font.bold', 'font.italic', 'font.script',
  'horizontal', 'wrap', 'wrapStrategy', 'numberFormat', 'rotation', 'rotationVertical', 'indent', 'shrinkToFit'])

/** Paint-only properties cannot change glyph metrics, wrapping or automatic row height. */
function heightStyle(source: SheetStyleSource | SheetCellStylePatch | undefined) {
  if (source == null || typeof source === 'string') return source
  return [source.font?.family, source.font?.size, source.font?.bold, source.font?.italic, source.font?.script,
    source.horizontal, source.wrap, source.wrapStrategy, source.numberFormat, source.rotation, source.rotationVertical,
    source.indent, source.shrinkToFit]
}
function heightResets(properties: readonly SheetCellStyleProperty[] | null | undefined) {
  const relevant = properties?.filter(property => heightProperties.has(property))
  return relevant?.length ? relevant : undefined
}

export function modelAutoHeightCellSignature(cell: SpreadsheetCell | undefined): string {
  if (!cell || cell.value === null && !cell.formula && !cell.display && !cell.image && !cell.richText?.length && !cell.metadata?.publicBody) return ''
  return JSON.stringify([cell.value, cell.formula, cell.display, cell.dataType, cell.cachedDataType,
    heightStyle(cell.style), heightStyle(cell.authoredStyle), cell.authoredStyleReference,
    heightResets(cell.clearedStyleProperties), heightStyle(cell.themeStyle), cell.richText, cell.image, cell.metadata?.publicBody])
}

export function viewAutoHeightCellSignature(cell: ExcelCellView | undefined): string {
  if (!cell || cell.rawValue === null && !cell.formula && !cell.displayValue && !cell.value && !cell.image && !cell.richText?.length && !cell.metadata?.publicBody) return ''
  return JSON.stringify([cell.value, cell.formula, cell.rawValue, cell.cachedValue, cell.displayValue, cell.rawNumberFormat, cell.numberFormat,
    cell.dataType, cell.cachedDataType, cell.fontFamily, cell.fontSize, cell.fontScript, cell.bold, cell.italic, cell.align,
    cell.wrap, cell.wrapStrategy, cell.rotation, cell.rotationVertical, cell.indent, cell.shrinkToFit,
    cell.richText, cell.image, cell.metadata?.publicBody, heightStyle(cell.authoredStyle ?? undefined), cell.authoredStyleReference,
    heightResets(cell.clearedStyleProperties), heightStyle(cell.themeStyle)])
}
