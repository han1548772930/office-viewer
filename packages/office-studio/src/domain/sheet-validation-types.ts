export const SheetDataValidationTypes = {
  Any: 'any',
  Whole: 'whole',
  Decimal: 'decimal',
  TextLength: 'textLength',
  Date: 'date',
  Time: 'time',
  Checkbox: 'checkbox',
  List: 'list',
  ListMultiple: 'listMultiple',
  Custom: 'custom',
} as const

export type SheetDataValidationType = typeof SheetDataValidationTypes[keyof typeof SheetDataValidationTypes]

const validationTypes = new Set<string>(Object.values(SheetDataValidationTypes))

export function isSheetDataValidationType(value: unknown): value is SheetDataValidationType {
  return typeof value === 'string' && validationTypes.has(value)
}

export function isSheetListValidation(type: unknown): type is typeof SheetDataValidationTypes.List | typeof SheetDataValidationTypes.ListMultiple {
  return type === SheetDataValidationTypes.List || type === SheetDataValidationTypes.ListMultiple
}

export function isSheetDropdownValidation(type: SheetDataValidationType): boolean {
  return isSheetListValidation(type) || type === SheetDataValidationTypes.Date || type === SheetDataValidationTypes.Time
}
