import type { PivotFieldModel, PivotTableOptions } from '../../../domain/model.ts'

/** Fixed 1.6.3 BaseLayout: two filter cells and one separator per column. */
export function pivotTablePageLayout(fields: readonly PivotFieldModel[], options: PivotTableOptions) {
  assertPivotTableLayoutOptions(options)
  const wrap = options.pageWrap ?? 1, over = options.pageOverThenDown === true
  const filters = fields.filter(field => field.area === 'filter').sort((first, second) => first.position - second.position)
  const rows = over ? Math.ceil(filters.length / wrap) : Math.min(filters.length, wrap)
  const columns = filters.length ? (over ? Math.min(filters.length, wrap) : Math.ceil(filters.length / wrap)) * 3 - 1 : 0
  return { rows, columns, fields: filters.map((field, index) => ({ field,
    row: over ? Math.floor(index / wrap) : index % wrap,
    column: (over ? index % wrap : Math.floor(index / wrap)) * 3 })) }
}

/** The UI bounds pageWrap to 20; the public model accepts positive integers. */
export function assertPivotTableLayoutOptions(options: Partial<PivotTableOptions>): void {
  if (options.repeatColLabels !== undefined && typeof options.repeatColLabels !== 'boolean'
    || options.pageOverThenDown !== undefined && typeof options.pageOverThenDown !== 'boolean') {
    throw new TypeError('Invalid pivot column-label or page-direction option')
  }
  if (options.rowSubtotalPosition !== undefined && options.rowSubtotalPosition !== 'top' && options.rowSubtotalPosition !== 'bottom') {
    throw new TypeError('Invalid pivot row subtotal position')
  }
  if (options.pageWrap !== undefined && (!Number.isSafeInteger(options.pageWrap) || options.pageWrap < 1 || options.pageWrap > 1_048_576)) {
    throw new RangeError('Pivot pageWrap must be a positive integer within the worksheet bounds')
  }
}
