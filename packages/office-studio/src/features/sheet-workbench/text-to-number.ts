import type { ExcelCellView } from '../../services/excelViewAdapter.ts'
import { classifySheetNumberFormat } from './sheet-number-format.ts'
import { parseSheetNumberEdit, type SheetNumberEditOptions } from './sheet-number-format-edit.ts'

const numericText = /^[+-]?(?:\d+\.?\d*|\.\d+)(?:e[+-]?\d+)?$/i

export function convertTextToNumber(cell: ExcelCellView, options: SheetNumberEditOptions = {}): ExcelCellView | undefined {
  if (cell.formula || typeof cell.rawValue === 'boolean' || cell.rawValue === null) return undefined
  const isTextFormat = cell.rawNumberFormat ? classifySheetNumberFormat(cell.rawNumberFormat) === 'text' : cell.numberFormat === 'text'
  if (typeof cell.rawValue === 'number' && !isTextFormat) return undefined
  const text = cell.rawValue ?? cell.value
  if (typeof text === 'string' && !text.trim()) return undefined
  const parsed = typeof text === 'string' && !numericText.test(text.trim())
    ? parseSheetNumberEdit(text.trim(), undefined, 'General', options) : undefined
  const value = parsed?.value ?? (typeof text === 'string' && !numericText.test(text.trim()) ? undefined : Number(typeof text === 'string' ? text.trim() : text))
  if (typeof value !== 'number' || !Number.isFinite(value)) return undefined
  const pattern = parsed?.numberFormat && (isTextFormat || !cell.rawNumberFormat || /^general$/i.test(cell.rawNumberFormat))
    ? parsed.numberFormat : isTextFormat ? 'General' : undefined
  const format = pattern ? classifySheetNumberFormat(pattern) : undefined
  const metadata = cell.metadata ? { ...cell.metadata } : undefined
  if (metadata) for (const key of ['publicBody', 'sheetImagePublicDrawingId', 'clipboardHtml', 'clipboardHtmlOriginal', 'officeCellBodySource', 'officeSheetCellImageProjection']) delete metadata[key]
  return { ...cell, value: String(value), rawValue: value, dataType: 'number', cachedDataType: null,
    displayValue: undefined, richText: null, image: null, metadata,
    ...(pattern ? { numberFormat: format === 'custom' ? undefined : format, rawNumberFormat: pattern } : {}) }
}
