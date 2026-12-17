/** Serialized model kinds shared by the editor, commands and sync protocol. */
export const OfficeKinds = { Workbook: 'workbook', Document: 'document' } as const
export type OfficeKind = typeof OfficeKinds[keyof typeof OfficeKinds]

export function isOfficeKind(value: unknown): value is OfficeKind {
  return value === OfficeKinds.Workbook || value === OfficeKinds.Document
}
