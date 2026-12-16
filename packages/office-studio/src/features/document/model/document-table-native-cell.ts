import type { DocumentCell, DocumentTable } from './document-model'
import { isDocumentCellTextDirection } from './document-model'
import { assertDocumentTableBorder, assertDocumentTableColor, assertDocumentTableMargin, DOCUMENT_TABLE_BORDER_SIDES as sides, documentTableCellMargin } from './document-table-style'

export function cellBaseline(table: DocumentTable, cell: DocumentCell, nativeWidth: number): Record<string, unknown> {
  const style = cell.style
  const borderValues = Object.fromEntries(sides.flatMap(side => {
    const border = style.borders?.[side]
    return border === undefined ? [] : [[side, { width: border.width, color: border.color, style: border.style }]]
  }))
  return { preferredWidth: style.preferredWidth ?? null, tcW: nativeWidth, textDirection: style.textDirection ?? null,
    hideMark: style.tcHideMark ?? null, tcFitText: style.tcFitText ?? null, noWrap: style.noWrap ?? null, tcBorders: borderValues, shd: style.fill ?? style.background ?? null,
    tcMar: style.margin ? sides.map(side => style.marginSides && !style.marginSides.includes(side) ? null : documentTableCellMargin(table, cell)[side]) : null, vAlign: style.verticalAlign ?? 'top' }
}

const record = (value: unknown): value is Record<string, unknown> => !!value && typeof value === 'object' && !Array.isArray(value)

// DTO object order can change after a native round trip. Compare only the
// primitive fields of a width or a single side, never serialized objects.
function sameValue(a: unknown, b: unknown): boolean {
  return a === b || (record(a) && record(b) && Object.keys(a).length === Object.keys(b).length
    && Object.keys(a).every(key => Object.prototype.hasOwnProperty.call(b, key) && a[key] === b[key]))
}

function restoredSides(current: Record<string, unknown>, previous: Record<string, unknown>, physical: Record<string, unknown>, rebase = false) {
  const tcBorders: Record<string, unknown> = {}
  const tcMar = sides.map((side, index) => {
    const border = (dto: Record<string, unknown>) => record(dto.tcBorders) ? dto.tcBorders[side] : undefined
    const inset = (dto: Record<string, unknown>) => Array.isArray(dto.tcMar) ? dto.tcMar[index] ?? null : null
    const fallback = rebase ? previous : current
    const value = border(sameValue(border(current), border(previous)) ? physical : fallback)
    if (value !== undefined) tcBorders[side] = value
    return inset(inset(current) === inset(previous) ? physical : fallback)
  })
  return { tcMar: tcMar.some(value => value != null) ? tcMar : null, tcBorders }
}

/** A physical row can become independent by splitting or by deleting its owner.
 * Edits made while merged take precedence, just as in the tcPr writer. */
export function restoreNativeDocumentTableCell(table: DocumentTable, cell: DocumentCell, source: Record<string, unknown>, promote = false): void {
  const { ownerCellId: _owner, rowId: _row, colSpan: _span, physicalBaseline: physical, ...properties } = source
  const previous = properties.baseline
  if (!record(physical) || !record(previous)) {
    cell.style.nativeProperties = properties
    return
  }
  const { style } = cell
  const current = cellBaseline(table, cell, 0)
  const unchanged = (key: string) => sameValue(current[key], previous[key])
  if (unchanged('textDirection')) {
    if (isDocumentCellTextDirection(physical.textDirection)) style.textDirection = physical.textDirection
    else delete style.textDirection
  }
  for (const key of ['tcHideMark', 'tcFitText', 'noWrap'] as const) {
    const name = key === 'tcHideMark' ? 'hideMark' : key
    if (!unchanged(name)) continue
    const flag = physical[name]
    if (typeof flag === 'boolean') style[key] = flag
    else delete style[key]
  }
  if (unchanged('shd')) {
    delete style.background
    delete style.fill
    if (typeof physical.shd === 'string') {
      assertDocumentTableColor(physical.shd)
      style.fill = physical.shd
    }
  }
  if (unchanged('vAlign')) {
    const align = physical.vAlign
    if (align === 'top' || align === 'center' || align === 'bottom') style.verticalAlign = align
  }
  const restored = restoredSides(current, previous, physical)
  if ('tcMar' in physical && 'tcMar' in previous) {
    delete style.margin
    delete style.marginSides
    const values = restored.tcMar
    if (Array.isArray(values) && values.length === sides.length) {
      const margin = { top: 0, right: 0, bottom: 0, left: 0 }
      const direct = sides.filter((side, index) => {
        const value = values[index]
        if (value == null) return false
        margin[side] = value
        return true
      })
      assertDocumentTableMargin(margin)
      if (direct.length) style.margin = margin
      if (direct.length && direct.length < sides.length) style.marginSides = direct
    }
  }
  if (record(physical.tcBorders) && record(previous.tcBorders)) {
    style.borders = {}
    for (const side of sides) {
      const border = restored.tcBorders[side]
      if (!record(border)) continue
      const { width, color, style: line } = border
      if (typeof width !== 'number' || typeof color !== 'string' || (line !== 'solid' && line !== 'dash' && line !== 'dot')) {
        throw new TypeError('表格续格边框无效')
      }
      assertDocumentTableBorder({ width, color, style: line })
      style.borders[side] = { width, color, style: line }
    }
  }
  if (unchanged('preferredWidth')) {
    const width = physical.preferredWidth
    if (width == null) delete style.preferredWidth
    else if (record(width)) {
      const { type, value } = width
      if (type === 'auto' || type === 'nil') style.preferredWidth = { type }
      else if ((type === 'pct' || type === 'dxa') && typeof value === 'number' && Number.isFinite(value) && value >= 0) {
        style.preferredWidth = { type, value }
      } else throw new TypeError('表格续格首选宽度无效')
    }
  }
  cell.style.nativeProperties = { ...properties, baseline: physical }
  if (promote && record(style.nativeContinuations)) {
    // In the remaining rows, only change the owner reference for properties
    // that were actually restored. Pending edits still need to reach the writer.
    const rebased = restoredSides(current, previous, physical, true)
    // Row-deletion preflight shares continuation records with the live model.
    // Replace each rebased record so a preview cannot overwrite its source.
    const continuations = { ...style.nativeContinuations }
    for (const [offset, entry] of Object.entries(continuations)) {
      if (!record(entry) || !record(entry.baseline)) continue
      const baseline: Record<string, unknown> = { ...entry.baseline }
      if ('tcMar' in physical && 'tcMar' in previous) baseline.tcMar = rebased.tcMar?.slice() ?? null
      if (record(physical.tcBorders) && record(previous.tcBorders)) baseline.tcBorders = { ...rebased.tcBorders }
      for (const key of ['textDirection', 'hideMark', 'tcFitText', 'noWrap', 'shd', 'vAlign', 'preferredWidth']) {
        if (unchanged(key)) baseline[key] = physical[key]
      }
      continuations[offset] = { ...entry, baseline }
    }
    style.nativeContinuations = continuations
  }
}
