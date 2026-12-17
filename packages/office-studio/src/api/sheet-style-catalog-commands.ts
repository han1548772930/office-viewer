import { SheetAxes } from '../domain/sheet-axis-structure.ts'
import type { Disposable } from './events.ts'
import type { OfficeStudio } from './office-studio.ts'
import type { CellRange, SheetCellStylePatch, SheetStyleSource, SpreadsheetSheet, WorkbookModel } from '../domain/model.ts'
import { normalizeSheetStyleInput, type SheetStyleInput } from '../features/sheet-workbench/sheet-style-inheritance.ts'
import { equivalentModelData } from '../platform/commands/model-equivalence.ts'

export const SHEET_STYLE_CATALOG_COMMANDS = Object.freeze({ add: 'sheet.command.add-styles', remove: 'sheet.command.remove-styles' })
export interface SheetStyleCatalogCommandInput { unitId: string; styles?: Record<string, SheetStyleInput>; styleKeys?: string[] }

export function sheetStyleCatalogCommandInput(id: string, value: unknown): SheetStyleCatalogCommandInput {
  if (!value || typeof value !== 'object' || Array.isArray(value) || !('unitId' in value)
    || typeof value.unitId !== 'string' || !value.unitId.trim()) throw new TypeError('工作簿样式目录命令参数无效。')
  if (id === SHEET_STYLE_CATALOG_COMMANDS.add) {
    if (!('styles' in value) || !value.styles || typeof value.styles !== 'object' || Array.isArray(value.styles)) throw new TypeError('样式目录必须为对象。')
    const styles: Record<string, SheetCellStylePatch> = Object.create(null)
    for (const [key, style] of Object.entries(value.styles)) {
      if (!key.trim()) throw new TypeError('样式 ID 不能为空。')
      // Styles.addCustomStyle ignores nullish entries. An existing entry is
      // replaced as a complete style, rather than merged property by property.
      if (style === undefined || style === null) continue
      if (typeof style !== 'object' || Array.isArray(style)) throw new TypeError('样式目录条目必须为样式对象。')
      const normalized = normalizeSheetStyleInput(style)
      if (!normalized || typeof normalized === 'string') throw new TypeError('样式目录不能引用另一条目录样式。')
      styles[key] = normalized
    }
    return { unitId: value.unitId, styles }
  }
  if (id !== SHEET_STYLE_CATALOG_COMMANDS.remove || !('styleKeys' in value) || !Array.isArray(value.styleKeys)
    || value.styleKeys.some(key => typeof key !== 'string' || !key.trim())) throw new TypeError('请提供要删除的样式 ID 数组。')
  return { unitId: value.unitId, styleKeys: [...new Set<string>(value.styleKeys)] }
}

/** All style consumers are checked, including empty cells under axis/default styles. */
function styleUseRanges(workbook: WorkbookModel, sheet: SpreadsheetSheet, changed: ReadonlySet<string>): CellRange[] {
  const uses = (value: SheetStyleSource | undefined) => typeof value === 'string' && changed.has(value)
  const full = { startRow: 0, endRow: 1_048_575, startCol: 0, endCol: 16_383 }
  if (uses(workbook.defaultStyle) || uses(sheet.defaultStyle)) return [full]
  const ranges: CellRange[] = []
  for (const [axis, styles, spans] of [['row', sheet.rowStyles, sheet.rowStyleSpans], ['column', sheet.columnStyles, sheet.columnStyleSpans]] as const) {
    const add = (start: number, end: number) => ranges.push(axis === SheetAxes.Row ? { ...full, startRow: start, endRow: end } : { ...full, startCol: start, endCol: end })
    for (const [index, style] of Object.entries(styles ?? {})) if (uses(style)) add(Number(index), Number(index))
    for (const span of spans ?? []) if (uses(span.value)) add(span.start, span.end)
  }
  for (const cell of Object.values(sheet.cells)) if (uses(cell.authoredStyleReference) || uses(cell.themeStyle)) {
    const merge = sheet.mergedRanges.find(range => cell.row >= range.startRow && cell.row <= range.endRow && cell.col >= range.startCol && cell.col <= range.endCol)
    ranges.push(merge ?? { startRow: cell.row, endRow: cell.row, startCol: cell.col, endCol: cell.col })
  }
  return ranges
}

export function registerSheetStyleCatalogCommands(api: OfficeStudio): Disposable {
  const registrations = Object.values(SHEET_STYLE_CATALOG_COMMANDS).map(id => api.registerCommand<SheetStyleCatalogCommandInput, boolean>(id, raw => {
    const input = sheetStyleCatalogCommandInput(id, raw), workbook = api.getWorkbookModel(input.unitId)
    if (!workbook) throw new Error('工作簿已不存在。')
    const changed = new Set(id === SHEET_STYLE_CATALOG_COMMANDS.add
      ? Object.keys(input.styles!).filter(key => !equivalentModelData(workbook.styles?.[key], input.styles![key]))
      : input.styleKeys!.filter(key => Object.hasOwn(workbook.styles ?? {}, key)))
    if (!changed.size) return true
    const assertPermissions = () => {
      api.assertCanEditWorksheet(input.unitId, workbook.activeSheetId)
      for (const sheet of workbook.sheets) {
        const ranges = styleUseRanges(workbook, sheet, changed)
        if (!ranges.length) continue
        api.assertCanEditWorksheet(input.unitId, sheet.id)
        for (const range of ranges) api.assertCanEditRange(input.unitId, sheet.id, range)
      }
    }
    assertPermissions()
    return api.commitWorkbook(input.unitId, id === SHEET_STYLE_CATALOG_COMMANDS.add ? '添加工作簿样式' : '删除工作簿样式', candidate => {
      assertPermissions()
      const catalog = { ...candidate.styles }
      for (const key of changed) {
        if (id === SHEET_STYLE_CATALOG_COMMANDS.remove) delete catalog[key]
        else Object.defineProperty(catalog, key, { value: input.styles![key], enumerable: true, configurable: true, writable: true })
      }
      candidate.styles = catalog
    }, { preserveStyleInheritance: true })
  }))
  return { dispose: () => { for (const registration of registrations) registration.dispose() } }
}
