import { array, record } from './validation.ts'
import type { SpreadsheetSheet } from '../domain/model.ts'

/** Bind the native ID in a historic log to a model sheet independently of name or tab order. */
export function bindImportedWorkbookRevisions(input: unknown, sheets: readonly SpreadsheetSheet[]) {
  const source = record(input)
  const sheetsByName = new Map(sheets.map(sheet => [sheet.name, sheet.id]))
  return {
    ...source,
    sheets: array(source.sheets).flatMap(value => {
      const binding = record(value)
      const sheetKey = typeof binding.sheetKey === 'string' ? sheetsByName.get(binding.sheetKey) : undefined
      return sheetKey === undefined ? [] : [{ sheetKey, nativeId: binding.nativeId }]
    }),
  }
}
