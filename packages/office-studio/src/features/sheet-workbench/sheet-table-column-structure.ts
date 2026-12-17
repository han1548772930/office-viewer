import { SheetAxes, SheetAxisEditKinds } from '../../domain/sheet-axis-structure.ts'
import { createCell, type SheetTableColumn, type SheetTableModel, type SpreadsheetSheet } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { mapSheetCellShiftPosition, type SheetCellShiftEdit } from '../../domain/sheet-cell-shift.ts'

function maximumNativeColumnId(table: SheetTableModel): number {
  let maximum = table.columns.reduce((value, column) => Math.max(value, column.officeColumnId ?? 0), 0)
  // Removed columns can still exist in retained native source. Reserve their
  // IDs too, so new columns never inherit an old column's unknown properties.
  const xml = table.officeSource?.xml
  if (!xml) return maximum
  const native = new Set(['http://schemas.openxmlformats.org/spreadsheetml/2006/main', 'http://purl.oclc.org/ooxml/spreadsheetml/main'])
  const decode = (value: string): string => value.replace(/&(?:#x([0-9a-f]+)|#(\d+)|(amp|quot|apos|lt|gt));/gi, (_match, hex, decimal, named) => {
    if (named) return ({ amp: '&', quot: '"', apos: "'", lt: '<', gt: '>' } as Record<string, string>)[String(named).toLowerCase()]!
    const point = Number.parseInt(hex ?? decimal, hex ? 16 : 10)
    return point >= 0 && point <= 0x10ffff ? String.fromCodePoint(point) : ''
  })
  const stack: Array<{ name: string; namespace: string; namespaces: Map<string, string> }> = []
  const tokens = /<!--[\s\S]*?-->|<!\[CDATA\[[\s\S]*?\]\]>|<\?[\s\S]*?\?>|<(?:[^"'<>]|"[^"]*"|'[^']*')*>/g
  for (const token of xml.matchAll(tokens)) {
    const text = token[0]
    if (/^<!|^<\?/.test(text)) continue
    if (/^<\//.test(text)) { stack.pop(); continue }
    const qualified = /^<([^\s/>]+)/.exec(text)?.[1]
    if (!qualified) continue
    const attrs = new Map([...text.matchAll(/([^\s=<>/"']+)\s*=\s*(["'])([\s\S]*?)\2/g)].map(attr => [attr[1]!, decode(attr[3]!)]))
    const namespaces = new Map(stack.at(-1)?.namespaces ?? [])
    for (const [name, value] of attrs) if (name === 'xmlns') namespaces.set('', value); else if (name.startsWith('xmlns:')) namespaces.set(name.slice(6), value)
    const separator = qualified.indexOf(':'), name = qualified.slice(separator + 1), namespace = namespaces.get(separator < 0 ? '' : qualified.slice(0, separator)) ?? ''
    if (stack.length === 2 && stack[0]!.name === 'table' && native.has(stack[0]!.namespace)
      && stack[1]!.name === 'tableColumns' && native.has(stack[1]!.namespace) && name === 'tableColumn' && native.has(namespace)) {
      const id = attrs.get('id')
      if (id && /^\d+$/.test(id)) maximum = Math.max(maximum, Number(id))
    }
    if (!/\/\s*>$/.test(text)) stack.push({ name, namespace, namespaces })
  }
  return maximum
}

/** Allocate identities without inventing a worksheet insertion coordinate.
 * Metadata resizing may grow to the left even when the table ends at XFD. */
export function allocateSheetTableColumns(table: SheetTableModel, count: number, suggestedIndex = 0): SheetTableColumn[] {
  if (!Number.isSafeInteger(count) || count < 0 || count > 16_384 || !Number.isSafeInteger(suggestedIndex) || suggestedIndex < 0) {
    throw new RangeError('新增表列的数量或起点无效。')
  }
  const names = new Set(table.columns.map(column => column.name.toLowerCase()))
  let nativeId = maximumNativeColumnId(table)
  if (!Number.isSafeInteger(nativeId) || nativeId < 0 || nativeId + count > 0xffff_ffff) throw new RangeError('新增表列的原生标识超过Office范围。')
  return Array.from({ length: count }, (_value, index) => {
    let sequence = suggestedIndex + index + 1, name = `Column${sequence}`
    while (names.has(name.toLowerCase())) name = `Column${++sequence}`
    names.add(name.toLowerCase())
    return { id: `table-column-${crypto.randomUUID()}`, name, officeColumnId: ++nativeId }
  })
}

/** A table column operation retains its left boundary, including prepend and
 * append. Generic cell/axis insertion instead moves ranges at their start. */
export function transformTargetSheetTableColumns(table: SheetTableModel, edit: SheetCellShiftEdit): SheetTableModel {
  const width = table.range.endCol - table.range.startCol + 1, offset = edit.start - table.range.startCol
  if (edit.axis !== SheetAxes.Column || edit.bandStart !== table.range.startRow || edit.bandEnd !== table.range.endRow
    || offset < 0 || offset > width || edit.kind === SheetAxisEditKinds.Delete && (offset + edit.count > width || edit.count >= width)
    || table.columns.length !== width) throw new RangeError('表格列移位范围与目标表格不一致。')
  const range = { ...table.range, endCol: table.range.endCol + (edit.kind === SheetAxisEditKinds.Insert ? edit.count : -edit.count) }
  if (range.endCol >= 16_384) throw new RangeError('表格列插入超出Office列上限。')
  const next = cloneModel(table)
  const columns = [...next.columns]
  if (edit.kind === SheetAxisEditKinds.Delete) columns.splice(offset, edit.count)
  else {
    const inserted = allocateSheetTableColumns(table, edit.count, offset)
    columns.splice(offset, 0, ...inserted)
  }
  next.range = range; next.columns = columns
  if (next.autoFilter) {
    next.autoFilter.range = { ...next.autoFilter.range, startCol: range.startCol, endCol: range.endCol }
    next.autoFilter.columns = Object.fromEntries(Object.entries(table.autoFilter!.columns).flatMap(([column, rule]) => {
      const mapped = mapSheetCellShiftPosition(table.range.startRow, Number(column), edit)
      return mapped && mapped.col >= range.startCol && mapped.col <= range.endCol ? [[mapped.col, cloneModel(rule)]] : []
    }))
  }
  if (next.sortInfo) {
    const ids = new Set(columns.map(column => column.id))
    next.sortInfo.criteria = next.sortInfo.criteria.filter(criterion => ids.has(criterion.columnId))
  }
  return next
}

/** Inserted columns expose their actual names on Canvas and in native files.
 * The planner has already moved old cells and retains any inherited style. */
export function writeInsertedTableColumnHeaders(sheet: SpreadsheetSheet, table: SheetTableModel, edit: SheetCellShiftEdit): void {
  if (edit.kind !== SheetAxisEditKinds.Insert || !table.showHeaderRow) return
  for (let index = 0; index < edit.count; index++) {
    const col = edit.start + index, row = table.range.startRow, key = `${row}:${col}`
    const previous = sheet.cells[key], header = createCell(row, col, table.columns[col - table.range.startCol]!.name)
    if (previous) {
      header.style = cloneModel(previous.style)
      if (previous.authoredStyle) header.authoredStyle = cloneModel(previous.authoredStyle)
      if (previous.authoredStyleReference !== undefined) header.authoredStyleReference = previous.authoredStyleReference
      if (previous.clearedStyleProperties) header.clearedStyleProperties = [...previous.clearedStyleProperties]
      if (previous.themeStyle !== undefined) header.themeStyle = cloneModel(previous.themeStyle)
    }
    sheet.cells[key] = header
  }
}
