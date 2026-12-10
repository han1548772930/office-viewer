/** Univer 1.6.3 docs-table-ui/oi and ui/components/table-size-picker/TableSizePicker.tsx. */
export const DOCUMENT_TABLE_PICKER = Object.freeze({ rows: 10, columns: 14, defaultRows: 3, defaultColumns: 5, min: 1, max: 20 })

export function normalizeDocumentTablePickerDimension(value: unknown): number {
  return typeof value === 'number' && Number.isFinite(value)
    ? Math.min(DOCUMENT_TABLE_PICKER.max, Math.max(DOCUMENT_TABLE_PICKER.min, Math.floor(value)))
    : DOCUMENT_TABLE_PICKER.min
}
