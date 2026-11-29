import { normalizeSheetTableColumnPublicSource } from './sheet-table-column-source.ts'

/** TableMetaType is arbitrary JSON, separate from column metadata. Reuse the
 * existing finite/depth/node/UTF-16/1 MiB boundary instead of another codec. */
export function normalizeSheetTableMeta(value: unknown): Record<string, unknown> {
  try {
    return normalizeSheetTableColumnPublicSource({ dataType: 'none', meta: value, style: {} }).meta
  } catch (error) {
    const message = `TABLE_META_${error instanceof RangeError ? 'LIMIT' : 'INVALID'}: 表级meta必须是预算内的有限、无环普通JSON。`
    if (error instanceof RangeError) throw new RangeError(message, { cause: error })
    throw new TypeError(message, { cause: error })
  }
}
