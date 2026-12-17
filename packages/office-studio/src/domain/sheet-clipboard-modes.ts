export const SheetCopyTypes = { Copy: 'copy', Cut: 'cut' } as const
export type SheetCopyType = typeof SheetCopyTypes[keyof typeof SheetCopyTypes]

export function isSheetCopyType(value: unknown): value is SheetCopyType {
  return value === SheetCopyTypes.Copy || value === SheetCopyTypes.Cut
}

export const SheetPasteModes = {
  All: 'all',
  Values: 'values',
  Formulas: 'formulas',
  Formats: 'formats',
  ColumnWidths: 'columnWidths',
  ExceptBorders: 'exceptBorders',
  Comments: 'comments',
  Link: 'link',
} as const
export type SheetPasteMode = typeof SheetPasteModes[keyof typeof SheetPasteModes]

const pasteModes = new Set<string>(Object.values(SheetPasteModes))

export function isSheetPasteMode(value: unknown): value is SheetPasteMode {
  return typeof value === 'string' && pasteModes.has(value)
}
