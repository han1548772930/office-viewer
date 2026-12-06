import { array, record } from './validation.ts'
import type { CellStyle, SpreadsheetSheet } from '../domain/model.ts'

/** Bind the native ID in a historic log to a model sheet independently of name or tab order. */
export function bindImportedWorkbookRevisions(input: unknown, sheets: readonly SpreadsheetSheet[],
  normalizeStyle: (style: Record<string, unknown>, explicitProtection: boolean) => CellStyle) {
  const source = record(input)
  const sheetsByName = new Map(sheets.map(sheet => [sheet.name, sheet.id]))
  const restoredStyles = Object.fromEntries(Object.entries(record(source.restoredStyles))
    .filter(([key]) => /^(?:0|[1-9]\d{0,4})$/.test(key) && Number(key) <= 65_535)
    .map(([key, value]) => [key, { patternFill: null, ...normalizeStyle(record(value), true) }]))
  return {
    ...source,
    ...(source.restoredStyles === undefined ? {} : { restoredStyles }),
    sheets: array(source.sheets).flatMap(value => {
      const binding = record(value)
      const sheetKey = typeof binding.sheetKey === 'string' ? sheetsByName.get(binding.sheetKey) : undefined
      return sheetKey === undefined ? [] : [{ sheetKey, nativeId: binding.nativeId }]
    }),
  }
}
