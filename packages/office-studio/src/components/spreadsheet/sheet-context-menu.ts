import { sheetTableContextSelection } from '../../features/sheet-tables/sheet-table-context-selection.ts'
import { SHEET_HYPERLINK_OPERATIONS, type SheetHyperlinkRequest } from '../../features/sheet-workbench/sheet-hyperlink.ts'
import type { GridHit, GridRange } from '../../rendering/spreadsheet/layout.ts'
import { SheetAxes, type SheetAxis, mergeSheetAxisIntervals } from '../../domain/sheet-axis-structure.ts'
import { sheetBorderLabels } from '../../features/sheet-workbench/sheet-cell-border.ts'
import { SHEET_BORDER_FORMAT_COMMANDS } from '../../features/sheet-workbench/sheet-border-format-command.ts'
import { sheetClipboardCommandCapability, type SheetClipboardCapabilities } from '../../features/sheet-workbench/sheet-clipboard-capabilities.ts'
import { SHEET_CELL_SHIFT_CONFIRM_COMMANDS } from '../../features/sheet-workbench/sheet-cell-shift-command.ts'
import { SHEET_IMAGE_COMMANDS } from '../../features/sheet-images/sheet-image-commands.ts'
import type { ApiRange } from '../../api/events.ts'
import { createSheetOutlineContextMenuItem } from '../../features/sheet-outline/sheet-outline-menu.ts'
import type { SheetOutlineCommandContext, SheetOutlineCommandInput } from '../../features/sheet-outline/sheet-outline-command.ts'
import type { OfficeTranslator } from '../../i18n/office-i18n.ts'
import type { RibbonGroup, RibbonItem } from '../../platform/ribbon/ribbon-schema.ts'
import { SHEET_TABLE_ROW_COMMANDS } from '../../features/sheet-tables/sheet-table-rows.ts'
import { SHEET_TABLE_COLUMN_COMMANDS } from '../../features/sheet-tables/sheet-table-columns.ts'
import type { SheetTableFilterTarget } from '../../features/sheet-tables/sheet-table-filter.ts'
import { OPEN_SHEET_TABLE_SETTINGS_OPERATION } from '../../features/sheet-tables/sheet-table-config.ts'
import { sheetCanvasReadOnlyCommandAllowed } from './sheet-canvas-read-only.ts'
import { SHEET_CELL_NOTE_COMMANDS } from '../../api/sheet-cell-note-commands'
import { SHEET_CELL_THREAD_COMMANDS } from '../../api/sheet-cell-thread-commands'
import { SHEET_PIVOT_CHART_UI_COMMANDS, type SheetPivotChartUiInput } from '../../api/sheet-pivot-chart-ui-commands.ts'

export interface SheetContextMenuItem {
  id: string
  label: string
  translationKey?: string
  count?: number
  commandId: string
  type?: 'divider'
  params?: unknown
  disabled?: boolean
  hidden?: boolean
  active?: boolean
  disabledReason?: string
  separatorBefore?: boolean
  quick?: boolean
  icon?: string
  children?: SheetContextMenuItem[]
}

export interface SheetContextMenuContext {
  readOnly?: boolean
  canEditView?: boolean
  clipboardCapabilities?: SheetClipboardCapabilities
  sheetId: string
  canDeleteRow: boolean
  canDeleteColumn: boolean
  frozen: boolean
  hasHiddenRows: boolean
  hasHiddenColumns: boolean
  canClearFormat?: boolean
  canFormat?: boolean
  sort?: { disabled: boolean; currentDisabled: boolean; ascendingLocked: boolean; descendingLocked: boolean; customLocked: boolean }
  pivotTableInsert?: { disabled: boolean; input: SheetPivotChartUiInput }
  canConvertText?: boolean
  hasHyperlink?: boolean
  hyperlink?: { params: SheetHyperlinkRequest; openParams?: SheetHyperlinkRequest; disabled: boolean; addLabel: string; openLabel: string }
  cellNote?: { present: boolean; editable: boolean; visible?: boolean; locked?: SheetCellNoteMenuLocks;
    params: { key: string; unitId?: string; sheetId: string; expectedRevision?: number; expectedHistoryGeneration?: number; expectedUserId?: string } }
  cellThread?: { present: boolean; params: NonNullable<SheetContextMenuContext['cellNote']>['params'] }
  hasCellImages?: boolean
  canSaveCellImages?: boolean
  contextImage?: { id: string; row: number; column: number }
  canShiftHorizontally?: boolean
  canShiftVertically?: boolean
  selectedRanges?: readonly GridRange[]
  rowCount?: number
  columnCount?: number
  canStructureRows?: boolean
  canStructureColumns?: boolean
  axisDimension?: { size: number; disabled: boolean; params: import('../../features/sheet-workbench/sheet-axis-dimensions.ts').SheetAxisDimensionCommandInput }
  canVisibilityRows?: boolean
  canVisibilityColumns?: boolean
  sparkline?: { ranges: ApiRange[]; primary: string; canEdit: boolean; canDelete: boolean; canDeleteGroup: boolean; expectedRevision?: number }
  outline?: { context: SheetOutlineCommandContext; owner: Pick<SheetOutlineCommandInput, 'expectedRevision' | 'expectedHistoryGeneration' | 'expectedUserId'> }
  table?: { target: SheetTableFilterTarget; startRow: number; endRow: number; startCol: number; endCol: number;
    firstDataRow: number; lastDataRow: number; canEditRows: boolean; canEditColumns: boolean; canEdit: boolean }
}

export type SheetCellNoteMenuLocks = Readonly<Partial<Record<'open' | 'remove' | 'toggleVisibility', boolean>>>

export function sheetContextMenuSelectionHit(primary: Extract<GridHit, { kind: 'cell' }>, selection: GridRange | undefined,
  dimensions: { rowCount: number; columnCount: number }): GridHit {
  const fullRows = selection?.startColumn === 0 && selection.endColumn === dimensions.columnCount - 1
  const fullColumns = selection?.startRow === 0 && selection.endRow === dimensions.rowCount - 1
  const rangeType = selection?.rangeType ?? (fullRows && fullColumns ? 3 : fullRows ? 1 : fullColumns ? 2 : 0)
  if (rangeType === 3) return { kind: 'all' }
  if (rangeType === 1) return { kind: 'row', row: primary.row }
  if (rangeType === 2) return { kind: 'column', column: primary.column }
  return primary
}

export function translateSheetContextMenuItems(source: readonly SheetContextMenuItem[], translate: OfficeTranslator): SheetContextMenuItem[] {
  return source.flatMap(item => {
    if (item.hidden) return []
    const text = item.type === 'divider' ? '' : translate(item.translationKey ?? `sheet.context-menu.${item.id}`, item.label)
    const label = item.count === undefined ? text : text.includes('{count}') ? text.replaceAll('{count}', String(item.count))
      : item.count > 1 && text !== item.label ? `${text} (${item.count})` : text
    const entry = { ...item, label, separatorBefore: false,
      children: item.children ? translateSheetContextMenuItems(item.children, translate) : undefined }
    return item.separatorBefore ? [{ id: `${item.id}-separator`, label: '', commandId: '', type: 'divider' as const }, entry] : [entry]
  })
}

export function sheetContextMenuFeatureSearchContext(hit: GridHit, context: SheetContextMenuContext, translate: OfficeTranslator): RibbonGroup[] {
  function toRibbonItems(source: readonly SheetContextMenuItem[]): RibbonItem[] {
    return source.flatMap(item => {
      if (item.type === 'divider') return []
      const entry: RibbonItem = { id: item.id, type: item.children ? 'menu' : 'button', title: item.label,
        commandId: item.commandId || undefined, params: item.params, disabled: item.disabled, disabledReason: item.disabledReason,
        children: item.children ? toRibbonItems(item.children) : undefined }
      return [entry]
    })
  }
  const items = toRibbonItems(translateSheetContextMenuItems(createSheetContextMenuItems(hit, context), translate))
  return items.length ? [{ id: 'sheet.context-menu', title: translate('sheet.context-menu.search-group', '右键菜单'), items }] : []
}

function targetParams(hit: GridHit, sheetId: string, axis: SheetAxis, offset = 0) {
  const index = axis === SheetAxes.Row
    ? hit.kind === SheetAxes.Row || hit.kind === 'cell' ? hit.row : undefined
    : hit.kind === SheetAxes.Column || hit.kind === 'cell' ? hit.column : undefined
  return index === undefined ? undefined : { sheetId, index: index + offset }
}

export function sheetContextStructureTarget(hit: GridHit, options: Pick<SheetContextMenuContext, 'sheetId' | 'selectedRanges' | 'rowCount' | 'columnCount'>, axis: SheetAxis) {
  const rows = options.rowCount ?? 1_048_576, columns = options.columnCount ?? 16_384
  const selected = options.selectedRanges ?? []
  const inside = selected.some(range => hit.kind === 'cell'
    ? hit.row >= range.startRow && hit.row <= range.endRow && hit.column >= range.startColumn && hit.column <= range.endColumn
    : hit.kind === SheetAxes.Row ? range.startColumn === 0 && range.endColumn === columns - 1 && hit.row >= range.startRow && hit.row <= range.endRow
      : hit.kind === SheetAxes.Column && range.startRow === 0 && range.endRow === rows - 1 && hit.column >= range.startColumn && hit.column <= range.endColumn)
  const index = axis === SheetAxes.Row ? hit.kind === SheetAxes.Row || hit.kind === 'cell' ? hit.row : 0 : hit.kind === SheetAxes.Column || hit.kind === 'cell' ? hit.column : 0
  const intervals = mergeSheetAxisIntervals(inside ? selected.map(range => axis === SheetAxes.Row
    ? { start: range.startRow, end: range.endRow } : { start: range.startColumn, end: range.endColumn }) : [{ start: index, end: index }])
  const ranges = intervals.map(interval => axis === SheetAxes.Row ? { startRow: interval.start, endRow: interval.end, startCol: 0, endCol: columns - 1 }
    : { startRow: 0, endRow: rows - 1, startCol: interval.start, endCol: interval.end })
  return { params: { sheetId: options.sheetId, ranges }, count: intervals.reduce((sum, interval) => sum + interval.end - interval.start + 1, 0), continuous: intervals.length === 1 }
}

export function createSheetContextMenuItems(hit: GridHit, options: SheetContextMenuContext): SheetContextMenuItem[] {
  if (hit.kind !== 'cell' && hit.kind !== SheetAxes.Row && hit.kind !== SheetAxes.Column && hit.kind !== 'all') return []

  const clipboardItems: SheetContextMenuItem[] = [
    { id: 'copy', label: '复制', commandId: 'sheet.command.copy', quick: true, icon: 'CopyDoubleIcon' },
    { id: 'cut', label: '剪切', commandId: 'sheet.command.cut', quick: true, icon: 'CutIcon' },
    { id: 'paste', label: '粘贴', commandId: 'sheet.command.paste', quick: true, icon: 'PasteSpecialDoubleIcon' },
    { id: 'copy-special', label: '选择性复制', commandId: '', icon: 'CopyDoubleIcon', separatorBefore: true, children: [
      { id: 'copy-formulas', label: '仅复制公式', commandId: 'sheet.command.copy-formulas' },
    ] },
    {
      id: 'paste-special', label: '选择性粘贴', commandId: '', icon: 'PasteSpecialDoubleIcon', children: [
        { id: 'paste-values', label: '仅粘贴值', commandId: 'sheet.command.paste-values' },
        { id: 'paste-formats', label: '仅粘贴格式', commandId: 'sheet.command.paste-formats' },
        { id: 'paste-column-widths', label: '仅粘贴列宽', commandId: 'sheet.command.paste-column-widths' },
        { id: 'paste-except-borders', label: '仅粘贴边框以外内容', commandId: 'sheet.command.paste-except-borders' },
        { id: 'paste-formulas', label: '仅粘贴公式', commandId: 'sheet.command.paste-formulas' },
        { id: 'paste-comments', label: '仅粘贴批注和评论', commandId: 'sheet.command.paste-comments' },
        { id: 'paste-link', label: '粘贴链接', commandId: 'sheet.command.paste-link' },
      ],
    },
    { id: 'clear-selection', label: '清除', commandId: '', icon: 'ClearFormatDoubleIcon', children: [
      { id: 'clear-content', label: '清除内容', commandId: 'sheet.command.clear-content' },
      { id: 'clear-format', label: '清除格式', commandId: 'sheet.command.clear-format', disabled: options.canClearFormat === false },
      { id: 'clear-all', label: '清除全部', commandId: 'sheet.command.clear-all', disabled: options.canClearFormat === false },
      { id: 'clear-comments', label: '清除批注和评论', commandId: 'sheet.command.clear-comments' },
    ] },
    { id: 'borders', label: '边框', translationKey: 'sheet.items.sheet.menu.borders', commandId: '', icon: 'AllBorderIcon', disabled: options.canFormat === false,
      children: Object.entries(sheetBorderLabels).map(([preset, label]) => ({
        id: `border-${preset}`, label, translationKey: `sheet.items.sheet.menu.border.${preset}`,
        commandId: SHEET_BORDER_FORMAT_COMMANDS.position, params: preset, disabled: options.canFormat === false,
      })),
    },
    ...(options.canConvertText ? [{ id: 'text-to-number', label: '文本转数字', commandId: 'sheet.command.text-to-number', icon: 'ConvertToNumberIcon' }] : []),
  ]
  function withClipboardCapability(item: SheetContextMenuItem): SheetContextMenuItem[] {
    const menuId = item.id === 'copy-special' ? 'sheet.menu.copy-special' : item.id === 'paste-special' ? 'sheet.menu.paste-special' : item.commandId
    const entry = options.clipboardCapabilities && sheetClipboardCommandCapability(options.clipboardCapabilities, menuId)
    if (item.hidden || entry?.hidden) return []
    return [{ ...item, ...(entry ? { disabled: entry.disabled, disabledReason: entry.reason } : {}),
      ...(item.children ? { children: item.children.flatMap(withClipboardCapability) } : {}) }]
  }
  const clipboard = clipboardItems.flatMap(withClipboardCapability)
  const imageActions: SheetContextMenuItem[] = options.hasCellImages ? [{ id: 'save-cell-images', label: '保存图片', commandId: SHEET_IMAGE_COMMANDS.saveCell,
    icon: 'SaveImagesIcon', separatorBefore: true, disabled: options.canSaveCellImages === false,
    params: { sheetId: options.sheetId, showSaveDialog: true } }] : []
  if (hit.kind === 'cell' && options.contextImage) imageActions.push({ id: 'edit-cell-image', label: '图片属性', commandId: SHEET_IMAGE_COMMANDS.edit, icon: 'ImageIcon', disabled: options.canFormat === false,
    params: { sheetId: options.sheetId, imageId: options.contextImage.id, row: options.contextImage.row, column: options.contextImage.column } })
  const linkActions: SheetContextMenuItem[] = []
  if (hit.kind === 'cell') {
    const link = options.hyperlink
    if (link && !options.readOnly) linkActions.push({ id: 'insert-hyperlink', label: link.addLabel,
      commandId: SHEET_HYPERLINK_OPERATIONS.insert, params: link.params, disabled: link.disabled, icon: 'LinkIcon', separatorBefore: true })
    if (options.hasHyperlink) linkActions.push({ id: 'open-hyperlink', label: link?.openLabel ?? '打开超链接',
      commandId: SHEET_HYPERLINK_OPERATIONS.open, params: link?.openParams ?? link?.params ?? { key: hit.key }, icon: 'LinkIcon', separatorBefore: !linkActions.length })
  }
  const threadActions: SheetContextMenuItem[] = []
  if (hit.kind === 'cell' && options.cellThread) threadActions.push({ id: 'open-cell-thread',
    label: options.cellThread.present ? '查看评论' : '新建评论', commandId: SHEET_CELL_THREAD_COMMANDS.open,
    params: options.cellThread.params, separatorBefore: true })
  const noteActions: SheetContextMenuItem[] = []
  const note = options.cellNote
  if (hit.kind === 'cell' && note) {
    noteActions.push({ id: 'open-cell-note', icon: 'AddNoteIcon',
      label: note.present ? note.editable ? '编辑批注' : '查看批注' : '添加批注',
      translationKey: note.present ? undefined : 'sheet.items.sheet.operation.open-cell-note',
      commandId: SHEET_CELL_NOTE_COMMANDS.open, disabled: note.locked?.open, params: note.params, separatorBefore: true })
    if (note.present) noteActions.push(
      { id: 'delete-cell-note', label: '删除批注', icon: 'DeleteNoteIcon', commandId: SHEET_CELL_NOTE_COMMANDS.remove,
        disabled: !note.editable || note.locked?.remove, params: note.params },
      { id: 'toggle-cell-note', label: '显示/隐藏批注', icon: 'HideNoteIcon', commandId: SHEET_CELL_NOTE_COMMANDS.toggleVisibility,
        active: note.visible === true, disabled: !note.editable || note.locked?.toggleVisibility, params: note.params },
    )
  }
  if (options.readOnly) return [...clipboard, ...linkActions, ...threadActions, ...noteActions].flatMap(item => {
    const children = item.children?.filter(child => sheetCanvasReadOnlyCommandAllowed(child.commandId))
    return sheetCanvasReadOnlyCommandAllowed(item.commandId) || children?.length ? [{ ...item, children }] : []
  })
  const freeze: SheetContextMenuItem[] = [
    { id: 'freeze', label: '冻结', commandId: '', icon: 'FreezeToSelectedIcon', disabled: options.canEditView === false, children: [
      ...(hit.kind === 'cell' || hit.kind === 'all' ? [{ id: 'freeze-selection', label: '冻结至活动单元格',
        commandId: 'sheet.command.freeze-selection', icon: 'FreezeToSelectedIcon', params: hit.kind === 'cell' ? { row: hit.row, column: hit.column } : undefined }] : []),
      ...(hit.kind === SheetAxes.Row || hit.kind === 'cell' && hit.row > 0 ? [{ id: 'freeze-row', label: `冻结至第 ${hit.row + 1} 行`,
        commandId: 'sheet.command.set-row-frozen', icon: 'FreezeRowIcon', params: { row: hit.row } }] : []),
      ...(hit.kind === SheetAxes.Column || hit.kind === 'cell' && hit.column > 0 ? [{ id: 'freeze-column', label: `冻结至第 ${hit.column + 1} 列`,
        commandId: 'sheet.command.set-col-frozen', icon: 'FreezeColumnIcon', params: { column: hit.column } }] : []),
      ...(hit.kind === SheetAxes.Column ? [] : [{ id: 'freeze-first-row', label: '冻结首行', commandId: 'sheet.command.freeze-first-row', icon: 'FreezeRowIcon' }]),
      ...(hit.kind === SheetAxes.Row ? [] : [{ id: 'freeze-first-column', label: '冻结首列', commandId: 'sheet.command.freeze-first-column', icon: 'FreezeColumnIcon' }]),
      { id: 'unfreeze', label: '取消冻结', commandId: 'sheet.command.unfreeze', icon: 'CancelFreezeIcon', disabled: !options.frozen },
    ] },
  ]
  const range = hit.kind === SheetAxes.Row ? `A${hit.row + 1}:${columnLabel(16383)}${hit.row + 1}`
    : hit.kind === SheetAxes.Column ? `${columnLabel(hit.column)}1:${columnLabel(hit.column)}1048576`
      : hit.kind === 'cell' ? hit.key : undefined
  const protect: SheetContextMenuItem = {
    id: 'protect-range', label: '保护行列', commandId: '', icon: 'ProtectIcon', children: [
      { id: 'protect-range-add', label: '新增保护范围', commandId: 'sheet.operation.open-range-protection', icon: 'LockIcon', params: { sheetId: options.sheetId, ...(range ? { range } : {}), mode: 'add' } },
      { id: 'protect-range-view', label: '查看所有保护范围', commandId: 'sheet.operation.open-range-protection', icon: 'EyeIcon', params: { sheetId: options.sheetId, ...(range ? { range } : {}) } },
    ],
  }
  const rowTarget = { ...targetParams(hit, options.sheetId, 'row'), ...options.axisDimension?.params }
  const columnTarget = { ...targetParams(hit, options.sheetId, 'column'), ...options.axisDimension?.params }
  const rowStructure = sheetContextStructureTarget(hit, options, 'row'), columnStructure = sheetContextStructureTarget(hit, options, 'column')
  const pivotTable = options.pivotTableInsert
  const pivotTableActions: SheetContextMenuItem[] = pivotTable ? [{ id: SHEET_PIVOT_CHART_UI_COMMANDS.selectPivotTableRange,
    label: '数据透视表', translationKey: 'sheet.items.sheet.operation.open-pivot', icon: 'PivotTableIcon',
    commandId: SHEET_PIVOT_CHART_UI_COMMANDS.selectPivotTableRange, disabled: pivotTable.disabled, params: pivotTable.input,
    separatorBefore: hit.kind === SheetAxes.Column || !options.sort }] : []
  const outlineActions = (axis: SheetAxis): SheetContextMenuItem[] => {
    const entry = createSheetOutlineContextMenuItem(options.outline?.context, axis)
    if (entry.hidden) return []
    const context = options.outline!.context
    return [{ id: entry.id, label: entry.title, commandId: '', icon: 'OutlineIcon', disabled: entry.disabled, children: entry.children?.map(child => ({
      id: child.id, label: child.title, commandId: child.commandId ?? child.id, disabled: child.disabled, disabledReason: child.disabledReason,
      params: { ...(child.params && typeof child.params === 'object' ? child.params : {}), ...options.outline!.owner,
        unitId: context.unitId, subUnitId: context.sheetId, ranges: context.selections, host: 'workbench' },
    })) }]
  }
  const sparklineActions: SheetContextMenuItem[] = options.sparkline ? [{ id: 'sheet.sparkline.context-menu-id', label: '迷你图', commandId: '',
    icon: 'SparklineIcon', separatorBefore: true, children: [
      { id: 'edit-sparkline', label: '编辑迷你图', commandId: 'sheet.operation.open-sparkline-panel', disabled: !options.sparkline.canEdit,
        disabledReason: options.sparkline.canEdit ? undefined : '没有查看迷你图完整数据来源的权限。',
        params: { sheetId: options.sheetId, ranges: options.sparkline.ranges, primary: options.sparkline.primary, expectedRevision: options.sparkline.expectedRevision } },
      { id: 'remove-sparkline', label: '删除迷你图', commandId: 'sheet.command.remove-sparkline', disabled: !options.sparkline.canDelete,
        params: { sheetId: options.sheetId, ranges: options.sparkline.ranges, expectedRevision: options.sparkline.expectedRevision, isSingle: true } },
      { id: 'remove-sparkline-group', label: '删除整组迷你图', commandId: 'sheet.command.remove-sparkline', disabled: !options.sparkline.canDeleteGroup,
        params: { sheetId: options.sheetId, ranges: options.sparkline.ranges, expectedRevision: options.sparkline.expectedRevision, isSingle: false } },
    ] }] : []
  const table = options.table, selectedTableRange = table && sheetTableContextSelection(table, options.selectedRanges ?? [])
  const tableActions: SheetContextMenuItem[] = []
  if (hit.kind === 'cell' && table && selectedTableRange && selectedTableRange.startRow <= hit.row && hit.row <= selectedTableRange.endRow
    && selectedTableRange.startColumn <= hit.column && hit.column <= selectedTableRange.endColumn) {
    const { rows, columns } = selectedTableRange
    const canTargetRows = rows.index >= table.firstDataRow && selectedTableRange.endRow <= table.lastDataRow
    const insert: SheetContextMenuItem[] = [], remove: SheetContextMenuItem[] = []
    if (canTargetRows) {
      insert.push({ id: 'table-row-before', label: '插入表格行', commandId: SHEET_TABLE_ROW_COMMANDS.insertSelection, params: table.target, disabled: !table.canEditRows })
      remove.push({ id: 'table-remove-rows', label: '删除表格行', commandId: SHEET_TABLE_ROW_COMMANDS.removeSelection, params: table.target,
        disabled: !table.canEditRows || table.endRow - table.startRow + 1 <= rows.count })
    }
    insert.push({ id: 'table-column-left', label: '插入表格列', commandId: SHEET_TABLE_COLUMN_COMMANDS.insert,
      params: { ...table.target, ...columns }, disabled: !table.canEditColumns })
    remove.push({ id: 'table-remove-columns', label: '删除表格列', commandId: SHEET_TABLE_COLUMN_COMMANDS.remove,
      params: { ...table.target, ...columns }, disabled: !table.canEditColumns || table.endCol - table.startCol + 1 <= columns.count })
    if (canTargetRows) insert.push({ id: 'table-row-after', label: '在下方插入表格行', commandId: SHEET_TABLE_ROW_COMMANDS.insert,
      params: { ...table.target, index: selectedTableRange.endRow + 1, count: rows.count }, disabled: !table.canEditRows, separatorBefore: true })
    insert.push({ id: 'table-column-right', label: '在右侧插入表格列', commandId: SHEET_TABLE_COLUMN_COMMANDS.insert,
      params: { ...table.target, index: selectedTableRange.endColumn + 1, count: columns.count }, disabled: !table.canEditColumns, separatorBefore: !canTargetRows })
    tableActions.push(
      { id: 'sheet.table.context-insert_menu-id', label: '表格插入', commandId: '', icon: 'InsertDoubleIcon', children: insert },
      { id: 'sheet.table.context-remove_menu-id', label: '表格删除', commandId: '', icon: 'ReduceDoubleIcon', children: remove },
    { id: 'table-append-rows', label: '在表末追加数据行', commandId: SHEET_TABLE_ROW_COMMANDS.append, params: table.target, disabled: !table.canEditRows },
    { id: 'table-calculated-column', label: '表格设置', commandId: OPEN_SHEET_TABLE_SETTINGS_OPERATION, params: table.target, disabled: !table.canEdit },
    )
  }

  if (hit.kind === SheetAxes.Row) return [
    ...clipboard,
    { id: 'insert-row-above', label: `在上方插入 ${rowStructure.count} 行`, count: rowStructure.count, commandId: 'sheet.command.insert-row-before', icon: 'InsertRowAboveDoubleIcon', params: rowStructure.params, separatorBefore: true, disabled: !rowStructure.continuous || options.canStructureRows === false },
    { id: 'insert-row-below', label: `在下方插入 ${rowStructure.count} 行`, count: rowStructure.count, commandId: 'sheet.command.insert-row-after', icon: 'InsertRowBelowDoubleIcon', params: rowStructure.params, disabled: !rowStructure.continuous || options.canStructureRows === false },
    { id: 'delete-row', label: '删除选中行', commandId: 'sheet.command.delete-row', icon: 'DeleteRowDoubleIcon', params: rowStructure.params, disabled: !options.canDeleteRow || options.canStructureRows === false },
    { id: 'hide-row', label: '隐藏选中行', commandId: 'sheet.command.hide-row-confirm', icon: 'HideDoubleIcon', params: rowStructure.params, disabled: options.canVisibilityRows === false },
    { id: 'show-hidden-rows', label: '显示隐藏行', commandId: 'sheet.command.set-specific-rows-visible', icon: 'EyeIcon', params: rowStructure.params, disabled: !options.hasHiddenRows || options.canVisibilityRows === false },
    { id: 'row-height', label: '行高', commandId: 'sheet.command.set-row-height', icon: 'AdjustHeightDoubleIcon', params: rowTarget, disabled: options.axisDimension?.disabled },
    { id: 'auto-fit-row', label: '适合数据', commandId: 'sheet.command.auto-fit-row', icon: 'AutoHeightDoubleIcon', params: rowTarget, disabled: options.axisDimension?.disabled },
    ...outlineActions('row'),
    ...freeze,
    protect,
    ...sparklineActions,
    ...imageActions,
  ]
  if (hit.kind === SheetAxes.Column) return [
    ...clipboard,
    { id: 'insert-column-left', label: `在左侧插入 ${columnStructure.count} 列`, count: columnStructure.count, commandId: 'sheet.command.insert-col-before', icon: 'LeftInsertColumnDoubleIcon', params: columnStructure.params, separatorBefore: true, disabled: !columnStructure.continuous || options.canStructureColumns === false },
    { id: 'insert-column-right', label: `在右侧插入 ${columnStructure.count} 列`, count: columnStructure.count, commandId: 'sheet.command.insert-col-after', icon: 'RightInsertColumnDoubleIcon', params: columnStructure.params, disabled: !columnStructure.continuous || options.canStructureColumns === false },
    { id: 'hide-column', label: '隐藏选中列', commandId: 'sheet.command.hide-col-confirm', icon: 'HideDoubleIcon', params: columnStructure.params, disabled: options.canVisibilityColumns === false },
    { id: 'show-hidden-columns', label: '显示隐藏列', commandId: 'sheet.command.set-col-visible-on-cols', icon: 'EyeIcon', params: columnStructure.params, disabled: !options.hasHiddenColumns || options.canVisibilityColumns === false },
    { id: 'delete-column', label: '删除选中列', commandId: 'sheet.command.delete-column', icon: 'DeleteColumnDoubleIcon', params: columnStructure.params, disabled: !options.canDeleteColumn || options.canStructureColumns === false },
    { id: 'column-width', label: '列宽', commandId: 'sheet.command.set-worksheet-col-width', icon: 'AdjustWidthDoubleIcon', params: columnTarget, disabled: options.axisDimension?.disabled },
    { id: 'auto-fit-column', label: '适合数据', commandId: 'sheet.command.auto-fit-column', icon: 'AutoWidthDoubleIcon', params: columnTarget, disabled: options.axisDimension?.disabled },
    ...outlineActions('column'),
    ...freeze,
    protect,
    ...pivotTableActions,
    ...sparklineActions,
    ...imageActions,
  ]
  if (hit.kind === 'all') return [
    ...clipboard,
    ...freeze,
    protect,
    ...imageActions,
  ]
  const sort = options.sort
  return [
    ...clipboard,
    ...linkActions,
    ...threadActions,
    ...sparklineActions,
    {
      id: 'insert-cells', label: '插入', commandId: '', icon: 'InsertDoubleIcon', separatorBefore: true, children: [
        { id: 'insert-row', label: '在上方插入行', commandId: 'sheet.command.insert-row-before', icon: 'InsertRowAboveDoubleIcon', params: rowStructure.params, disabled: !rowStructure.continuous || options.canStructureRows === false },
        { id: 'insert-column', label: '在左侧插入列', commandId: 'sheet.command.insert-col-before', icon: 'LeftInsertColumnDoubleIcon', params: columnStructure.params, disabled: !columnStructure.continuous || options.canStructureColumns === false },
        { id: 'insert-range-right', label: '右移单元格', commandId: SHEET_CELL_SHIFT_CONFIRM_COMMANDS.right, icon: 'InsertCellShiftRightDoubleIcon', disabled: options.canShiftHorizontally === false },
        { id: 'insert-range-down', label: '下移单元格', commandId: SHEET_CELL_SHIFT_CONFIRM_COMMANDS.down, icon: 'InsertCellDownDoubleIcon', disabled: options.canShiftVertically === false },
      ],
    },
    {
      id: 'delete-cells', label: '删除', commandId: '', icon: 'ReduceDoubleIcon', children: [
        { id: 'delete-column', label: '删除选中列', commandId: 'sheet.command.delete-column', icon: 'DeleteColumnDoubleIcon', params: columnStructure.params, disabled: !options.canDeleteColumn || options.canStructureColumns === false },
        { id: 'delete-row', label: '删除选中行', commandId: 'sheet.command.delete-row', icon: 'DeleteRowDoubleIcon', params: rowStructure.params, disabled: !options.canDeleteRow || options.canStructureRows === false },
        { id: 'delete-range-left', label: '左移单元格', commandId: SHEET_CELL_SHIFT_CONFIRM_COMMANDS.left, icon: 'DeleteCellShiftLeftDoubleIcon', disabled: options.canShiftHorizontally === false },
        { id: 'delete-range-up', label: '上移单元格', commandId: SHEET_CELL_SHIFT_CONFIRM_COMMANDS.up, icon: 'DeleteCellShiftUpDoubleIcon', disabled: options.canShiftVertically === false },
      ],
    },
    ...tableActions,
    ...(sort ? [{
      id: 'sheet.menu.sheets-sort-ctx', label: '排序', translationKey: 'sheet.items.sheet.menu.sort', icon: 'AscendingIcon',
      commandId: '', separatorBefore: true, disabled: sort.disabled, children: [
        { id: 'sheet.command.sort-range-asc-ctx', label: '升序', commandId: 'sheet.command.sort-ascending',
          translationKey: 'sheet.items.sheet.command.sort-ascending', icon: 'AscendingIcon', params: { extendSelection: false },
          disabled: sort.disabled || sort.currentDisabled || sort.ascendingLocked },
        { id: 'sheet.command.sort-range-asc-ext-ctx', label: '扩展选定区域升序', commandId: 'sheet.command.sort-ascending',
          translationKey: 'sheet.items.sheet.command.sort-ascending-extended', icon: 'ExpandAscendingIcon', params: { extendSelection: true },
          disabled: sort.disabled || sort.ascendingLocked },
        { id: 'sheet.command.sort-range-desc-ctx', label: '降序', commandId: 'sheet.command.sort-descending',
          translationKey: 'sheet.items.sheet.command.sort-descending', icon: 'DescendingIcon', params: { extendSelection: false },
          disabled: sort.disabled || sort.currentDisabled || sort.descendingLocked },
        { id: 'sheet.command.sort-range-desc-ext-ctx', label: '扩展选定区域降序', commandId: 'sheet.command.sort-descending',
          translationKey: 'sheet.items.sheet.command.sort-descending-extended', icon: 'ExpandDescendingIcon', params: { extendSelection: true },
          disabled: sort.disabled || sort.descendingLocked },
        { id: 'sheet.command.sort-range-custom-ctx', label: '自定义排序', commandId: 'sheet.operation.open-data-panel',
          translationKey: 'sheet.items.sheet.operation.open-data-panel', icon: 'CustomSortIcon', params: 'sort',
          disabled: sort.disabled || sort.customLocked },
      ],
    }] : []),
    ...pivotTableActions,
    ...freeze,
    protect,
    ...imageActions,
    ...noteActions,
    { id: 'screenshot', label: '复制为截图', commandId: 'sheet.operation.screenshot', icon: 'CopyDoubleIcon', separatorBefore: true,
      disabled: options.clipboardCapabilities?.copy.disabled, disabledReason: options.clipboardCapabilities?.copy.reason },
  ]
}

function columnLabel(index: number) {
  let column = index + 1
  let label = ''
  while (column > 0) {
    const remainder = (column - 1) % 26
    label = String.fromCharCode(65 + remainder) + label
    column = Math.floor((column - 1) / 26)
  }
  return label
}
