import { SheetAxes, type SheetAxis } from '../../domain/sheet-axis-structure.ts'
import { OPEN_SHEET_LEGACY_QUERY_OPERATION } from '../../api/sheet-legacy-query-commands.ts'
import { createFreehandRibbon, type FreehandRibbonState } from '../../platform/ribbon/freehand-ribbon.ts'
import { WORKBOOK_WINDOW_COMMANDS } from '../../api/workbook-native-protection-commands.ts'
import { WORKBOOK_REVISION_COMMANDS } from '../../api/workbook-revision-commands.ts'
import { OPEN_OFFICE_SIGNATURES } from '../../platform/ribbon/workbench-operations.ts'
import { WORKBOOK_EXTERNAL_LINK_COMMANDS } from '../../api/sheet-external-link-commands.ts'
import { SHEET_CELL_NOTE_COMMANDS } from '../../api/sheet-cell-note-commands'
import { SHEET_CELL_THREAD_COMMANDS } from '../../api/sheet-cell-thread-commands'
import { SHEET_VIEW_ZOOM_PRESETS } from '../../domain/view-zoom.ts'
import { SHEET_ZOOM_COMMANDS } from '../../domain/sheet-zoom.ts'
import { chartTypeSelectOptions, resolveChartType } from '../../features/charts/chart-catalog.ts'
import type { ChartType } from '../../domain/model.ts'
import { sheetCrosshairPalette, type SheetCrosshairSwatch } from '../../features/sheet-crosshair/crosshair-highlight.ts'
import { h, type Component } from 'vue'
import {
  ArrowDownRight, FoldVertical, FoldHorizontal, AArrowDown, AArrowUp, ArrowRightToLine, MoveRight, AlignCenter, AlignLeft, AlignRight, AlignVerticalJustifyCenter,
  AlignVerticalJustifyEnd, AlignVerticalJustifyStart, ArrowDownAZ, ArrowDownWideNarrow, ArrowUpAZ,
  BadgeDollarSign, Baseline, Bold, BookLock, Brush, Calculator, CalendarDays,
  ChartColumnIncreasing, ChartLine, ChartNoAxesColumnIncreasing, ChartNoAxesCombined,
  ClipboardCheck, ClipboardPaste, Clock, Columns3, CopyMinus, Crosshair, DecimalsArrowLeft, DecimalsArrowRight, Expand,
  Database, DatabaseZap, Eraser, FileCode2, FileInput, FileLock2, Filter, FilterX, FunctionSquare, Goal, Grid2X2, Group, History, Image, ImagePlus, Info, Italic, KeyRound, Link, ListFilter, LockKeyhole, Minimize, PaintBucket, Palette,
  MessageSquare, NotebookPen, PanelLeft, PanelTop, Pin, PinOff, Printer, Redo2, RefreshCw, RemoveFormatting, RotateCcw,
  RotateCw, Rows3, Search, SearchCode, Settings2, ShieldCheck, Shrink, Sigma, SquareCheck, SquarePen, Strikethrough,
  Superscript, Table2, TableCellsMerge, TableCellsSplit, TableProperties, TextCursor, Underline, Undo2, Ungroup, Workflow,
  WrapText, Waypoints, Percent, ArrowUpRight, CircleDot, Star,
} from 'lucide-vue-next'
import type { RibbonItem, RibbonOption, RibbonTab } from '../../platform/ribbon/ribbon-schema.ts'
import { fontSizeOptions, ribbonFontOptions, type OfficeFontList } from '../../platform/ribbon/ribbon-fonts.ts'
import { SHEET_COMMON_FUNCTION_CATALOG, SHEET_FUNCTION_CATALOG } from '../../features/sheet-workbench/sheet-function-catalog.ts'
import { SHEET_CALCULATION_OPTIONS_OPERATION, SHEET_INSERT_FUNCTION_OPERATION, SHEET_MORE_FUNCTIONS_OPERATION } from '../../api/sheet-function-commands.ts'
import { SHEET_TABLE_COMMANDS } from '../../features/sheet-tables/sheet-table-create.ts'
import { quickDropdownPresets } from '../../features/sheet-validation/quick-validation.ts'
import QuickDropdownPicker from './QuickDropdownPicker.vue'
import SheetBorderSelector from './SheetBorderSelector.vue'
import SheetBorderIcon from './SheetBorderIcon.vue'
import SheetNumberFormatControl from './SheetNumberFormatControl.vue'
import SheetColorControl from './SheetColorControl.vue'
import { SHEET_STANDARD_COLORS, sheetColorHex } from '../../features/sheet-workbench/sheet-colors.ts'
import { SHEET_NUMBER_FORMATS, sheetNumberFormatKey, sheetNumberFormatMenu, sheetNumberFormatPattern } from '../../features/sheet-workbench/sheet-number-format.ts'
import { SHEET_FUNCTION_CATEGORY_KEYS } from '../../i18n/sheet-function-category-labels.ts'
import { describeSheetNumberFormat } from '../../features/sheet-workbench/number-format-render.ts'
import { numberFormatCurrency, sheetCurrencySymbol } from '../../features/sheet-workbench/sheet-currency.ts'
import { sheetBorderLabels, sheetBorderStyleLabels, type SheetBorderOptions, type SheetBorderPreset } from '../../features/sheet-workbench/sheet-toolbar-format.ts'
import type { OfficeDirection } from '../../i18n/regional-settings.ts'
import { localizeRibbon, type OfficeTranslator } from '../../i18n/office-i18n.ts'
import { sheetClipboardCommandCapability, type SheetClipboardCapabilities } from '../../features/sheet-workbench/sheet-clipboard-capabilities.ts'
import { OPEN_SHEET_RANGE_THEME_OPERATION } from '../../features/sheet-workbench/sheet-range-theme-command.ts'
import { SHEET_IMAGE_COMMANDS } from '../../features/sheet-images/sheet-image-commands.ts'
import { SHEET_WATERMARK_COMMANDS } from '../../features/sheet-watermark/sheet-watermark-commands.ts'
import { SHEET_INSTANCE_WATERMARK_COMMANDS } from '../../features/sheet-watermark/sheet-watermark-instance.ts'
import { SHEET_PRINT_COMMANDS } from '../../features/sheet-print/sheet-print-commands.ts'
import SlicerQuickStylePicker from './SlicerQuickStylePicker.vue'
import { createSheetOutlineContextMenuItem, createSheetOutlineRibbonItem } from '../../features/sheet-outline/sheet-outline-menu.ts'
import type { SheetOutlineCommandContext } from '../../features/sheet-outline/sheet-outline-command.ts'
import { getSheetOutlineUpdate, type SheetOutlineAction } from '../../features/sheet-outline/sheet-outline.ts'
import { sheetOutlineErrorMessage } from '../../features/sheet-outline/sheet-outline-types.ts'
import { OPEN_SHEET_OUTLINE_SETTINGS_OPERATION } from './use-sheet-outline-workbench.ts'
import { QUICK_CONDITIONAL_FORMAT_COMMANDS, QUICK_CONDITIONAL_ICON_SETS, type QuickConditionalFormatSelection } from '../../features/conditional-formatting/quick-conditional-formatting.ts'
import { featureSearchRibbonItem, shortcutPanelRibbonItem } from '../../platform/ribbon/feature-search'
import { OFFICE_HISTORY_COMMANDS } from '../../features/history/office-history-ui.ts'
import { SHEET_PIVOT_CHART_UI_COMMANDS } from '../../api/sheet-pivot-chart-ui-commands.ts'
import { createSheetShapeRibbon, sheetShapeInsertRibbonItem, sheetShapeObjectRibbonItem, type SheetShapeRibbonState } from './sheet-shape-ribbon.ts'

export interface SlicerRibbonControlState {
  id: string
  type: 'slicer' | 'timeline'
  style?: string
  styleOwner?: import('../../features/slicer/slicer-style-catalog.ts').SlicerStyleOwner
  supportsConnections: boolean
  canConfigure: boolean
  revision: number
}

export interface SheetRibbonState {
  direction?: OfficeDirection
  workbookReviewAvailable?: boolean
  freehand?: FreehandRibbonState
  cellNote?: { present: boolean; editable: boolean; open: boolean }
  cellThread?: { present: boolean; open: boolean; editable?: boolean }
  commentPanel?: { available: boolean; open: boolean }
  sparklineAvailable?: boolean
  clipboardCapabilities?: SheetClipboardCapabilities
  fontList?: OfficeFontList
  fontEditable?: boolean
  clearFormatEditable?: boolean
  clearContentEditable?: boolean
  mergeEditable?: boolean
  numberFormatEditable?: boolean
  borderEditable?: boolean
  layoutEditable?: boolean
  formulaEditable?: boolean
  rangeProtectionEditable?: boolean
  nativeProtectionAvailable?: boolean
  nativeEditableRangesAvailable?: boolean
  rangeThemeEditable?: boolean
  imageEditable?: boolean
  backgroundImageEditable?: boolean
  hasBackgroundImage?: boolean
  watermarkEditable?: boolean
  printAvailable?: boolean
  printGridVisible?: boolean
  instanceWatermarkResettable?: boolean
  hasWatermark?: boolean
  instanceWatermarkOverride?: boolean
  painterActive?: boolean
  painterUnavailable?: boolean
  canUndo: boolean
  canRedo: boolean
  persistentHistory?: { available: boolean; disabled: boolean; unitId?: string }
  hasSheet: boolean
  canMerge: boolean
  canUnmerge: boolean
  mergeActive?: boolean
  drawingFocused?: boolean
  canDeleteRow: boolean
  canDeleteColumn: boolean
  chartInsertAvailable?: boolean
  chartAvailable: boolean
  chartSheet?: boolean
  chartTypeTarget?: { unitId: string; chartId: string; type: ChartType; revision: number; disabled: boolean }
  pivotChartAvailable?: boolean
  pivotTableInsertAvailable?: boolean
  pivotChartHasSource?: boolean
  pivotChartWithTableAvailable?: boolean
  slicerAvailable?: boolean
  timelineAvailable?: boolean
  tableAvailable?: boolean
  tableEditable?: boolean
  dataValidationAvailable: boolean
  findPanelAvailable?: boolean
  functionCatalogAvailable?: boolean
  calculationOptionsAvailable?: boolean
  quickValidationEditable?: boolean
  quickConditional?: QuickConditionalFormatSelection
  quickConditionalEditable?: boolean
  quickConditionalWorksheetEditable?: boolean
  shortcutPanelOpen?: boolean
  validationPanelOpen?: boolean
  hyperlinkAvailable?: boolean
  canSort: boolean
  textImportCanOpen?: boolean
  externalLinksCanOpen?: boolean
  legacyQueryVisible?: boolean
  legacyQueryCanOpen?: boolean
  xmlImportCanOpen?: boolean
  textToColumnsCanOpen?: boolean
  removeDuplicatesCanOpen?: boolean
  goalSeekCanOpen?: boolean
  solverCanOpen?: boolean
  dataRangeEditable?: boolean
  filterEnabled?: boolean
  filterHasCriteria?: boolean
  filterCanToggle?: boolean
  filterCriteriaEditable?: boolean
  filterPanelEditable?: boolean
  fontFamily: string | null
  fontSize: number | null
  fontScript?: import('../../domain/model.ts').SheetFontScript | null
  numberFormat: string | null
  numberFormatPattern?: string | null
  region?: string
  bold?: boolean
  italic?: boolean
  underline?: boolean
  strike?: boolean
  wrap?: boolean
  wrapStrategy?: 'overflow' | 'wrap' | 'clip' | null
  color?: string | null
  background?: string | null
  lastTextColor?: string
  lastBackgroundColor?: string
  defaultTextColor?: string
  defaultBackgroundColor?: string
  borderColor?: string | null
  borderOptions?: SheetBorderOptions
  borderPreset?: SheetBorderPreset
  onBorderOptions?: (value: SheetBorderOptions) => void
  align?: string
  vertical?: string
  rotation?: number | null
  rotationVertical?: boolean
  shrinkToFit?: boolean
  gridlines: boolean
  canEditView?: boolean
  freezeBoundary?: { row: number; column: string }
  frozen: boolean
  zoom: number
  zoomBlocked?: boolean
  fullscreen: boolean
  calculationMode?: 'automatic' | 'manual'
  outlineSummaryAbove?: boolean
  outlineSummaryLeft?: boolean
  outlineContext?: SheetOutlineCommandContext
  outlineSettingsAvailable?: boolean
  crosshairEnabled?: boolean
  crosshairToken?: string
  crosshairPalette?: readonly SheetCrosshairSwatch[]
  slicerControl?: SlicerRibbonControlState
  shapeControl?: SheetShapeRibbonState
}

const functionCategoryOrder = [
  '常用与统计', '财务', '逻辑', '文本', '日期与时间', '查找与引用', '数学', '统计', '工程', '信息', '数据库',
]
const supportedFunctionCategories = new Set(SHEET_FUNCTION_CATALOG.map(entry => entry.category))
const functionCategories = functionCategoryOrder.filter(category => category === '常用与统计' || supportedFunctionCategories.has(category))
const functionCategoryIcons: Record<string, Component> = {
  '常用与统计': FunctionSquare, 数学: Sigma, 逻辑: Workflow, 统计: ChartNoAxesColumnIncreasing,
  文本: TextCursor, '日期与时间': CalendarDays,
  '查找与引用': SearchCode, 财务: BadgeDollarSign, 工程: Settings2, 信息: Info, 数据库: Database,
}
const wrapIcons = { overflow: MoveRight, wrap: WrapText, clip: ArrowRightToLine } as const
const textRotationOptions: Array<[number | 'v', string, Component]> = [
  [0, '水平', Baseline], [-45, '左斜 45°', ArrowUpRight], [45, '右斜 45°', ArrowDownRight], ['v', '竖排', TextCursor], [-90, '左转 90°', RotateCcw], [90, '右转 90°', RotateCw],
]

/** The schema describes editor intents; UI, keyboard and menu callers use the same dispatcher. */
export function createSheetRibbon(state: SheetRibbonState, translate?: OfficeTranslator): RibbonTab[] {
  const button = (id: string, title: string, extra: Partial<RibbonItem> = {}): RibbonItem => ({
    id, title, commandId: id, type: 'button', disabled: !state.hasSheet, ...extra,
  })
  const { row: frozenRow, column: frozenCol } = state.freezeBoundary ?? { row: 1, column: 'A' }
  const clipboardButton = (id: string, title: string, extra: Partial<RibbonItem> = {}): RibbonItem => {
    const entry = state.clipboardCapabilities && sheetClipboardCommandCapability(state.clipboardCapabilities, extra.commandId ?? id)
    return button(id, title, { ...extra, ...(entry ? { hidden: entry.hidden, disabled: !state.hasSheet || entry.disabled, disabledReason: entry.reason } : {}) })
  }
  const pasteRoot = state.clipboardCapabilities?.ribbonPaste
  const quickDisabled = !state.dataValidationAvailable || state.quickValidationEditable === false
  const quick = (id: string, title: string, params: string, icon?: Component) => button(id, title, { commandId: 'sheet.operation.quick-data-validation', params, icon, disabled: quickDisabled })
  const tr: OfficeTranslator = translate ?? ((_key, fallback) => fallback)
  const numberFormatDisabled = !state.hasSheet || state.fontEditable === false || state.numberFormatEditable === false
  const fontDisabled = !state.hasSheet || state.fontEditable === false
  const borderDisabled = fontDisabled || state.borderEditable === false
  const formulaDisabled = !state.hasSheet || state.formulaEditable === false || state.drawingFocused === true
  const layoutDisabled = fontDisabled || state.layoutEditable === false
  const contentDisabled = !state.hasSheet || state.clearContentEditable === false
  const clearStyleDisabled = !state.hasSheet || (state.clearFormatEditable ?? state.clearContentEditable) === false
  const nativeProtectionDisabled = !state.hasSheet || state.nativeProtectionAvailable === false
  const printDisabled = !state.hasSheet || state.printAvailable === false
  const mergeDisabled = layoutDisabled || state.mergeEditable === false
  const selectedRotation = state.rotationVertical ? 'v' : state.rotation === undefined ? 0 : state.rotation
  const rotationIcon = textRotationOptions.find(([angle]) => angle === selectedRotation)?.[2] ?? Baseline
  const selectedWrapStrategy = state.wrapStrategy !== undefined ? state.wrapStrategy : state.wrap === undefined ? null : state.wrap ? 'wrap' : 'overflow'
  const mixedLabel = tr('common.mixed', '混合')
  const mark = (id: string, title: string, icon: Component, value: boolean | undefined, column: number, shortcut: string) => button(id, title, {
    icon, activated: value === true, disabled: fontDisabled, shortcut,
    tooltip: value === undefined ? `${tr(`sheet.items.${id}`, title)} (${tr('sheet.color.mixed', '混合')})` : tr(`sheet.items.${id}`, title), gridLayout: { row: 2, column },
  })
  const palette = (id: string, title: string, field: 'color' | 'background', icon: Component, column: number): RibbonItem => {
    const commandId = field === 'color' ? 'sheet.command.set-color' : 'sheet.command.set-background'
    const resetCommandId = field === 'color' ? 'sheet.command.reset-text-color' : 'sheet.command.reset-background-color'
    const resetTitle = field === 'color' ? tr('sheet.color.reset-text', '重置文字颜色') : tr('sheet.color.no-fill', '无填充')
    const defaultColor = field === 'color' ? state.defaultTextColor : state.defaultBackgroundColor
    const lastColor = (field === 'color' ? state.lastTextColor : state.lastBackgroundColor) ?? sheetColorHex(defaultColor) ?? (field === 'color' ? '#000000' : '#3f83f8')
    const selectedColor = state[field]
    return {
      id, title, type: 'split', commandId, params: lastColor, value: lastColor, swatch: lastColor, icon, disabled: fontDisabled,
      gridLayout: { row: 2, column }, inlineComponent: SheetColorControl, popupCommandId: commandId,
      popupProps: { title: tr(`sheet.items.${id}`, title), field, icon, commandId, resetCommandId, resetTitle, defaultColor, lastColor, selectedColor, mixed: selectedColor === undefined },
      children: [button(resetCommandId, resetTitle, { icon: RemoveFormatting, activated: selectedColor === null, disabled: fontDisabled }),
        ...SHEET_STANDARD_COLORS.map(color => button(`${id}.${color}`, color.toUpperCase(), { commandId, params: color, swatch: color, activated: sheetColorHex(selectedColor) === color, disabled: fontDisabled }))],
    }
  }
  const currencySymbol = sheetCurrencySymbol(state.region)
  const currentPattern = state.numberFormatPattern !== undefined ? state.numberFormatPattern
    : state.numberFormat && Object.hasOwn(SHEET_NUMBER_FORMATS, state.numberFormat) ? sheetNumberFormatPattern(state.numberFormat as keyof typeof SHEET_NUMBER_FORMATS, state.region) : null
  const currentFormatKey = sheetNumberFormatKey(currentPattern, state.region)
  const patternType = currentPattern ? describeSheetNumberFormat(currentPattern)?.type : undefined
  const currencyIcon: Component = (props: { size?: number }) => h('svg', {
    'aria-hidden': 'true', focusable: 'false', viewBox: '0 0 24 24', width: props.size ?? 16, height: props.size ?? 16,
  }, [h('text', {
    x: 12, y: 12, fill: 'currentColor', 'text-anchor': 'middle', 'dominant-baseline': 'central',
    'font-size': currencySymbol.length > 1 || currencySymbol === '﷼' ? 16 : 20, 'font-family': 'Arial, sans-serif',
    textLength: currencySymbol.length > 1 || currencySymbol === '﷼' ? 20 : undefined,
    lengthAdjust: 'spacingAndGlyphs',
  }, currencySymbol)])
  const borderIcon: Component = (props: { size?: number }) => h(SheetBorderIcon, { preset: state.borderPreset ?? 'all', size: props.size })
  const presetValues = quickDropdownPresets(tr)
  const presets = (['dropdown-yes-no', 'dropdown-status', 'dropdown-abc'] as const).map(id => ({ id, values: presetValues[id] }))
  const editDropdown = tr('sheet.validation.quick.edit-dropdown', '编辑下拉列表')
  const clearDropdown = tr('sheet.validation.quick.clear-dropdown', '清除下拉列表')
  const { dataBar, iconSet, clear: clearConditional } = QUICK_CONDITIONAL_FORMAT_COMMANDS
  const quickConditionalDisabled = !state.hasSheet || (state.quickConditionalEditable ?? state.fontEditable) === false
  const quickConditionalWorksheetDisabled = !state.hasSheet || (state.quickConditionalWorksheetEditable ?? state.quickConditionalEditable ?? state.fontEditable) === false
  const dataBarLabel = tr('conditional.quick.data-bar', '数据条')
  const iconSetLabel = tr('conditional.quick.icon-set', '图标集')
  const newConditionalLabel = tr('conditional.quick.create', '新建条件格式')
  const clearConditionalLabel = tr('conditional.quick.clear', '清除所选区域的规则')
  const quickIconSetStyles = {
    '3Stars': { label: tr('conditional.quick.rank', '等级'), icon: Star },
    '3TrafficLights1': { label: tr('conditional.quick.shape', '形状'), icon: CircleDot },
    '3Arrows': { label: tr('conditional.quick.direction', '方向'), icon: ArrowUpRight },
  }
  const newConditional = 'sheet.operation.open-conditional-formatting'
  const outlineContext = state.hasSheet ? state.outlineContext : undefined
  const rowOutlineMenu = createSheetOutlineContextMenuItem(outlineContext, 'row')
  const columnOutlineMenu = createSheetOutlineContextMenuItem(outlineContext, 'column')
  const outlineActionState = (axis: SheetAxis, kind: 'toggle' | 'collapse' | 'expand' | 'summary-position', atStart = false) => {
    const selection = outlineContext?.selections?.length === 1 ? outlineContext.selections[0] : undefined
    if (!outlineContext || kind !== 'summary-position' && !selection) return { disabled: true }
    const action: SheetOutlineAction = kind === 'summary-position' ? { kind, axis, atStart } : {
      kind, axis, start: axis === SheetAxes.Row ? selection!.startRow : selection!.startCol,
      end: axis === SheetAxes.Row ? selection!.endRow : selection!.endCol,
    }
    try {
      return { disabled: !getSheetOutlineUpdate(outlineContext.sheet, action, outlineContext.userId) }
    } catch (error) {
      return { disabled: true, disabledReason: sheetOutlineErrorMessage(error) }
    }
  }
  const outlineItems: RibbonItem[] = [
    { id: 'sheet.menu.outline-details', type: 'menu', title: '分组显示', icon: Grid2X2, order: 20, disabled: rowOutlineMenu.disabled,
      gridLayout: { row: 1, column: 7 }, children: [
        { ...rowOutlineMenu.children![0]!, title: '组合行', icon: Group },
        { ...columnOutlineMenu.children![0]!, title: '组合列', icon: Group },
        { ...rowOutlineMenu.children![1]!, title: '取消行分组', icon: Ungroup },
        { ...columnOutlineMenu.children![1]!, title: '取消列分组', icon: Ungroup },
        button('sheet.operation.outline-toggle-rows', '折叠/展开行组', { icon: Grid2X2, ...outlineActionState('row', 'toggle') }),
        button('sheet.operation.outline-toggle-columns', '折叠/展开列组', { icon: Grid2X2, ...outlineActionState('column', 'toggle') }),
        button('sheet.operation.outline-collapse-rows', '隐藏行明细', outlineActionState('row', 'collapse')),
        button('sheet.operation.outline-expand-rows', '显示行明细', outlineActionState('row', 'expand')),
        button('sheet.operation.outline-collapse-columns', '隐藏列明细', outlineActionState('column', 'collapse')),
        button('sheet.operation.outline-expand-columns', '显示列明细', outlineActionState('column', 'expand')),
        { id: 'sheet.menu.outline-summary-rows', type: 'menu', title: '汇总行位置', children: [
          button('sheet.menu.outline-summary-below', '汇总行在下方', { commandId: 'sheet.command.set-outline-summary-position', params: { axis: 'row', atStart: false }, activated: !state.outlineSummaryAbove, ...outlineActionState('row', 'summary-position', false) }),
          button('sheet.menu.outline-summary-above', '汇总行在上方', { commandId: 'sheet.command.set-outline-summary-position', params: { axis: 'row', atStart: true }, activated: state.outlineSummaryAbove, ...outlineActionState('row', 'summary-position', true) }),
        ] },
        { id: 'sheet.menu.outline-summary-columns', type: 'menu', title: '汇总列位置', children: [
          button('sheet.menu.outline-summary-right', '汇总列在右侧', { commandId: 'sheet.command.set-outline-summary-position', params: { axis: 'column', atStart: false }, activated: !state.outlineSummaryLeft, ...outlineActionState('column', 'summary-position', false) }),
          button('sheet.menu.outline-summary-left', '汇总列在左侧', { commandId: 'sheet.command.set-outline-summary-position', params: { axis: 'column', atStart: true }, activated: state.outlineSummaryLeft, ...outlineActionState('column', 'summary-position', true) }),
        ] },
      ] },
    button(OPEN_SHEET_OUTLINE_SETTINGS_OPERATION, '大纲设置', { icon: Settings2, order: 21, disabled: !state.outlineSettingsAvailable,
      showLabel: true, gridLayout: { row: 2, column: 7, showLabel: true } }),
  ]
  const tabs: RibbonTab[] = [
    {
      id: 'home', title: '开始', order: 0, groups: [
        { id: 'clipboard', title: '剪贴板', order: 0, items: [
          button('sheet.command.undo', '撤销', { icon: state.direction === 'rtl' ? Redo2 : Undo2, disabled: !state.canUndo, shortcut: 'Ctrl+Z', gridLayout: { row: 1, column: 1, iconSize: 18 } }),
          button('sheet.command.redo', '重做', { icon: state.direction === 'rtl' ? Undo2 : Redo2, disabled: !state.canRedo, shortcut: 'Ctrl+Y', gridLayout: { row: 2, column: 1, iconSize: 18 } }),
          button('sheet.operation.format-painter', '格式刷', { icon: Brush, activated: Boolean(state.painterActive), disabled: !state.painterActive && (!state.hasSheet || state.painterUnavailable === true), subId: 'sheet.operation.continuous-format-painter', gridLayout: { row: 1, column: 2, showLabel: false } }),
          button('sheet.command.clear-format', '清除格式', { icon: RemoveFormatting, disabled: !state.hasSheet || state.clearFormatEditable === false, gridLayout: { row: 2, column: 2, showLabel: false } }),
          { ...button('sheet.command.paste', '粘贴', { icon: ClipboardPaste, shortcut: 'Ctrl+V',
            ...(pasteRoot ? { hidden: pasteRoot.hidden, disabled: !state.hasSheet || pasteRoot.disabled, disabledReason: pasteRoot.reason } : {}),
            gridLayout: { row: 1, column: 3, rowSpan: 2, showLabel: true } }), type: 'menu', children: [
            clipboardButton('sheet.menu.paste-all', '粘贴', { commandId: 'sheet.command.paste', titleKey: 'items.sheet.command.paste' }),
            clipboardButton('sheet.menu.paste-values', '仅粘贴值', { commandId: 'sheet.command.paste-values' }),
            clipboardButton('sheet.menu.paste-formats', '仅粘贴格式', { commandId: 'sheet.command.paste-formats' }),
            clipboardButton('sheet.menu.paste-column-widths', '仅粘贴列宽', { commandId: 'sheet.command.paste-column-widths' }),
            clipboardButton('sheet.menu.paste-except-borders', '仅粘贴边框以外内容', { commandId: 'sheet.command.paste-except-borders' }),
            clipboardButton('sheet.menu.paste-formulas', '仅粘贴公式', { commandId: 'sheet.command.paste-formulas' }),
            clipboardButton('sheet.menu.paste-comments', '仅粘贴批注和评论', { commandId: 'sheet.command.paste-comments' }),
            clipboardButton('sheet.menu.paste-link', '粘贴链接', { commandId: 'sheet.command.paste-link' }),
          ] },
        ] },
        { id: 'font', title: '字体', order: 10, items: [
          { id: 'sheet.command.set-font-family', commandId: 'sheet.command.set-font-family', type: 'select', edit: { kind: 'font' }, title: '字体', width: 180, disabled: !state.hasSheet || state.fontEditable === false, value: state.fontFamily, placeholder: '混合', gridLayout: { row: 1, column: 1, columnSpan: 4, width: 180, minWidth: 120 }, options: ribbonFontOptions(state.fontFamily, state.fontList) },
          { id: 'sheet.command.set-font-size', commandId: 'sheet.command.set-font-size', type: 'select', edit: { kind: 'number', min: 6, max: 400 }, title: '字号', width: 72, disabled: !state.hasSheet || state.fontEditable === false, value: state.fontSize, placeholder: '混合', gridLayout: { row: 1, column: 5, width: 72 }, options: fontSizeOptions },
          button('sheet.command.increase-font-size', '增大字号', { icon: AArrowUp, shortcut: 'Ctrl+Shift+.', disabled: !state.hasSheet || state.fontEditable === false, gridLayout: { row: 1, column: 6 } }),
          button('sheet.command.decrease-font-size', '减小字号', { icon: AArrowDown, shortcut: 'Ctrl+Shift+,', disabled: !state.hasSheet || state.fontEditable === false, gridLayout: { row: 1, column: 7 } }),
          mark('sheet.command.toggle-bold', '加粗', Bold, state.bold, 1, 'Ctrl+B'),
          mark('sheet.command.toggle-italic', '斜体', Italic, state.italic, 2, 'Ctrl+I'),
          mark('sheet.command.toggle-underline', '下划线', Underline, state.underline, 3, 'Ctrl+U'),
          mark('sheet.command.toggle-strike', '删除线', Strikethrough, state.strike, 4, 'Ctrl+Shift+X'),
          { id: 'sheet.menu.font-script', type: 'menu', title: '上下标', icon: Superscript, disabled: fontDisabled, hidden: state.drawingFocused,
            gridLayout: { row: 2, column: 8 }, children: [
              button('sheet.command.toggle-superscript', '上标', { activated: state.fontScript === 'superscript', disabled: fontDisabled }),
              button('sheet.command.toggle-subscript', '下标', { activated: state.fontScript === 'subscript', disabled: fontDisabled }),
              button('sheet.command.set-font-script', '普通基线', { params: 'baseline', activated: state.fontScript === 'baseline', disabled: fontDisabled }),
            ] },
          palette('sheet.menu.text-color', '文字颜色', 'color', Baseline, 7),
          palette('sheet.menu.fill', '填充颜色', 'background', PaintBucket, 6),
          { id: 'sheet.menu.borders', type: 'split', commandId: 'sheet.command.set-borders', title: '边框', icon: borderIcon, params: state.borderPreset ?? 'all', hidden: state.drawingFocused, disabled: borderDisabled, gridLayout: { row: 2, column: 5 },
            popupComponent: SheetBorderSelector, popupCommandId: 'sheet.command.set-borders', popupProps: {
              value: state.borderOptions ?? { style: 'thin', color: '#1f2937' }, preset: state.borderPreset ?? 'all', selectedColor: state.borderColor, mixed: state.borderColor === undefined, translate: tr, 'onUpdate:value': state.onBorderOptions,
            }, children: [
              ...Object.entries(sheetBorderLabels).map(([value, label]) => button(`sheet.menu.border.${value}`, label, { commandId: 'sheet.command.set-borders', params: value, disabled: borderDisabled })),
              { id: 'sheet.menu.border-style', type: 'menu', title: '边框样式', disabled: borderDisabled, children: Object.entries(sheetBorderStyleLabels).map(([value, label]) => button(`sheet.menu.border-style.${value}`, tr(`sheet.border.style.${value}`, label), { commandId: 'sheet.command.set-border-style', params: value, disabled: borderDisabled })) },
              { id: 'sheet.menu.border-color', type: 'menu', title: '边框颜色', disabled: borderDisabled, children: SHEET_STANDARD_COLORS.map(value => button(`sheet.menu.border-color.${value}`, value.toUpperCase(), { commandId: 'sheet.command.set-border-color', params: value, swatch: value, disabled: borderDisabled })) },
            ] },
        ] },
        { id: 'layout', title: '布局', order: 20, items: [
          { id: 'sheet.menu.horizontal-align', type: 'menu', title: '水平对齐', tooltip: state.align === undefined ? `水平对齐（${mixedLabel}）` : '水平对齐', icon: state.align === 'center' ? AlignCenter : state.align === 'right' ? AlignRight : AlignLeft, hidden: state.drawingFocused, disabled: layoutDisabled, gridLayout: { row: 1, column: 1 }, children: [
            button('sheet.command.align-left', '左对齐', { commandId: 'sheet.command.set-align', params: 'left', icon: AlignLeft, activated: state.align === 'left', disabled: layoutDisabled }),
            button('sheet.command.align-center', '居中', { commandId: 'sheet.command.set-align', params: 'center', icon: AlignCenter, activated: state.align === 'center', disabled: layoutDisabled }),
            button('sheet.command.align-right', '右对齐', { commandId: 'sheet.command.set-align', params: 'right', icon: AlignRight, activated: state.align === 'right', disabled: layoutDisabled }),
          ] },
          { id: 'sheet.menu.vertical-align', type: 'menu', title: '垂直对齐', tooltip: state.vertical === undefined ? `垂直对齐（${mixedLabel}）` : '垂直对齐', icon: state.vertical === 'top' ? AlignVerticalJustifyStart : state.vertical === 'bottom' ? AlignVerticalJustifyEnd : AlignVerticalJustifyCenter, hidden: state.drawingFocused, disabled: layoutDisabled, gridLayout: { row: 2, column: 1 }, children: [
            button('sheet.menu.vertical.top', '顶端对齐', { commandId: 'sheet.command.set-vertical-align', params: 'top', icon: AlignVerticalJustifyStart, activated: state.vertical === 'top', disabled: layoutDisabled }),
            button('sheet.menu.vertical.middle', '垂直居中', { commandId: 'sheet.command.set-vertical-align', params: 'middle', icon: AlignVerticalJustifyCenter, activated: state.vertical === 'middle', disabled: layoutDisabled }),
            button('sheet.menu.vertical.bottom', '底端对齐', { commandId: 'sheet.command.set-vertical-align', params: 'bottom', icon: AlignVerticalJustifyEnd, activated: state.vertical === 'bottom', disabled: layoutDisabled }),
          ] },
          { id: 'sheet.menu.text-wrap', type: 'menu', title: '文本换行', tooltip: selectedWrapStrategy === null ? `文本换行（${mixedLabel}）` : '文本换行', icon: wrapIcons[selectedWrapStrategy ?? 'overflow'], hidden: state.drawingFocused, disabled: layoutDisabled, gridLayout: { row: 1, column: 2 }, children: [
            button('sheet.menu.text-wrap.overflow', '溢出', { commandId: 'sheet.command.set-wrap-strategy', params: 'overflow', icon: wrapIcons.overflow, activated: selectedWrapStrategy === 'overflow', disabled: layoutDisabled }),
            button('sheet.menu.text-wrap.wrap', '自动换行', { commandId: 'sheet.command.set-wrap-strategy', params: 'wrap', icon: wrapIcons.wrap, activated: selectedWrapStrategy === 'wrap', disabled: layoutDisabled }),
            button('sheet.menu.text-wrap.clip', '截断', { commandId: 'sheet.command.set-wrap-strategy', params: 'clip', icon: wrapIcons.clip, activated: selectedWrapStrategy === 'clip', disabled: layoutDisabled }),
          ] },
          button('sheet.command.set-shrink-to-fit', '缩小字体填充', {
            icon: Shrink,
            activated: state.shrinkToFit === true && state.wrap !== true, disabled: layoutDisabled || state.wrap === true,
            tooltip: state.shrinkToFit === undefined ? `缩小字体填充（${mixedLabel}）` : '缩小字体填充',
            disabledReason: state.wrap === true ? '关闭自动换行后可使用缩小字体填充' : undefined,
            gridLayout: { row: 2, column: 2 },
          }),
          { id: 'sheet.menu.text-rotation', type: 'menu', title: '文字方向', tooltip: state.rotation === null ? `文字方向（${mixedLabel}）` : '文字方向', icon: rotationIcon, hidden: state.drawingFocused, disabled: layoutDisabled, gridLayout: { row: 1, column: 3 }, children: textRotationOptions.map(([angle, label, icon]) => button(`sheet.menu.text-rotation.${angle}`, label, {
            commandId: 'sheet.command.set-text-rotation', params: angle,
            disabled: layoutDisabled,
            activated: angle === selectedRotation,
            icon,
          })) },
          { id: 'sheet.menu.merge', type: 'menu', title: '合并单元格', icon: TableCellsMerge, hidden: state.drawingFocused, disabled: mergeDisabled || !state.canMerge && !state.canUnmerge, activated: state.mergeActive === true, gridLayout: { row: 2, column: 3 }, children: [
            button('sheet.command.merge-all', '全部合并', { commandId: 'sheet.command.merge', params: 'all', icon: TableCellsMerge, disabled: mergeDisabled || !state.canMerge }),
            button('sheet.command.merge-vertical', '垂直合并', { commandId: 'sheet.command.merge', params: 'vertical', icon: FoldVertical, disabled: mergeDisabled || !state.canMerge }),
            button('sheet.command.merge-horizontal', '水平合并', { commandId: 'sheet.command.merge', params: 'horizontal', icon: FoldHorizontal, disabled: mergeDisabled || !state.canMerge }),
            button('sheet.command.unmerge', '取消合并', { icon: TableCellsSplit, disabled: mergeDisabled || !state.canUnmerge }),
          ] },
        ] },
        { id: 'number', title: '数字', order: 30, items: [
          { id: 'sheet.command.set-number-format', commandId: 'sheet.command.set-number-format', type: 'select', title: '数字格式', width: 160, disabled: numberFormatDisabled,
            value: currentFormatKey === 'mixed' || currentFormatKey === 'custom' ? null : currentFormatKey, placeholder: '混合或自定义', gridLayout: { row: 1, column: 1, columnSpan: 4, width: 160 }, inlineComponent: SheetNumberFormatControl,
            popupCommandId: 'sheet.command.set-number-format', popupProps: { pattern: currentPattern, region: state.region, title: tr('sheet.number-format.title', '数字格式'), translate: tr },
            options: sheetNumberFormatMenu(state.region).flatMap<RibbonOption>(entry => entry.type === 'divider' ? [] : entry.type === 'more'
              ? [{ label: entry.label, value: entry.id, commandId: 'sheet.operation.open-custom-number-format' }]
              : [{ label: entry.label, value: entry.id, params: { pattern: entry.pattern } }]),
          },
          button('sheet.number-format.percent', '百分比格式', { commandId: 'sheet.command.set-percent-format', icon: Percent, disabled: numberFormatDisabled, activated: patternType === 'percent', gridLayout: { row: 2, column: 1 } }),
          button('sheet.number-format.currency', '货币格式', { commandId: 'sheet.command.set-currency-format', icon: currencyIcon, disabled: numberFormatDisabled,
            activated: currentPattern !== null && patternType === 'currency' && numberFormatCurrency(currentPattern) === currencySymbol, gridLayout: { row: 2, column: 2 } }),
          button('sheet.command.increase-decimals', '增加小数位', { icon: DecimalsArrowRight, disabled: numberFormatDisabled, gridLayout: { row: 2, column: 3 } }),
          button('sheet.command.decrease-decimals', '减少小数位', { icon: DecimalsArrowLeft, disabled: numberFormatDisabled, gridLayout: { row: 2, column: 4 } }),
        ] },
        { id: 'tools', title: '工具', order: 40, items: [
          { id: 'sheet.menu.cell-protection', type: 'menu', title: '单元格保护', icon: LockKeyhole, order: 5, disabled: layoutDisabled, children: [
            button('sheet.protection.lock', '锁定单元格', { commandId: 'sheet.command.set-cell-protection', disabled: layoutDisabled, params: { value: { locked: true } } }),
            button('sheet.protection.unlock', '取消单元格锁定', { commandId: 'sheet.command.set-cell-protection', disabled: layoutDisabled, params: { value: { locked: false } } }),
            button('sheet.protection.hide-formula', '隐藏公式', { commandId: 'sheet.command.set-cell-protection', disabled: layoutDisabled, params: { value: { hidden: true } } }),
            button('sheet.protection.show-formula', '显示公式', { commandId: 'sheet.command.set-cell-protection', disabled: layoutDisabled, params: { value: { hidden: false } } }),
          ] },
          // WBProtection.js group: workbook, sheet, editable exceptions; the
          // account-based protection manager remains a distinct command.
          button('sheet.operation.open-native-workbook-protection', '工作簿保护', { icon: BookLock, order: 6, disabled: nativeProtectionDisabled, showLabel: true }),
          button('sheet.operation.open-native-protection', '工作表保护', { icon: FileLock2, order: 7, disabled: nativeProtectionDisabled, showLabel: true }),
          button('sheet.operation.open-native-editable-ranges', '允许编辑区域', { icon: KeyRound, order: 8, disabled: nativeProtectionDisabled || state.nativeEditableRangesAvailable === false, showLabel: true }),
          // ONLYOFFICE common Protection.js + spreadsheet SignatureSettings.js.
          button(OPEN_OFFICE_SIGNATURES, '数字签名', { icon: ShieldCheck, order: 9, disabled: !state.hasSheet, showLabel: true }),
          button('sheet.operation.open-range-protection', '保护', { icon: ShieldCheck, params: { mode: 'add' }, disabled: !state.hasSheet || state.rangeProtectionEditable === false, showLabel: true, gridLayout: { row: 1, column: 1, rowSpan: 2, showLabel: true } }),
          shortcutPanelRibbonItem(tr('shortcut-panel.title', '快捷键面板'), state.shortcutPanelOpen),
          featureSearchRibbonItem(tr('feature-search.title', '搜索功能')),
          { id: 'sheet.menu.print', type: 'menu', title: '打印', icon: Printer, order: .01, showLabel: true, disabled: printDisabled,
            gridLayout: { row: 1, column: 3, rowSpan: 2, columnSpan: 2, showLabel: true }, children: [
              button(SHEET_PRINT_COMMANDS.open, '打印', { icon: Printer, order: 0, disabled: printDisabled }),
              button(SHEET_PRINT_COMMANDS.openGrid, '打印布局', { icon: Settings2, order: 1, disabled: printDisabled, activated: state.printGridVisible }),
            ] },
          { ...button('sheet.command.clear-content', '清除', { icon: Eraser, order: 3, showLabel: true, disabled: contentDisabled && clearStyleDisabled,
            gridLayout: { row: 1, column: state.persistentHistory?.available ? 7 : 5, rowSpan: 2, showLabel: true } }), type: contentDisabled ? 'menu' : 'split', children: [
            button('sheet.menu.clear-content', '清除内容', { commandId: 'sheet.command.clear-content', disabled: contentDisabled }),
            button('sheet.menu.clear-format', '清除格式', { commandId: 'sheet.command.clear-format', disabled: clearStyleDisabled }),
            button('sheet.menu.clear-comments', '清除批注和评论', { commandId: 'sheet.command.clear-comments', disabled: contentDisabled }),
            button('sheet.menu.clear-all', '清除全部', { commandId: 'sheet.command.clear-all', disabled: contentDisabled || clearStyleDisabled }),
          ] },
          button(OPEN_SHEET_RANGE_THEME_OPERATION, '范围主题', { icon: Palette, order: 4, showLabel: true, disabled: state.rangeThemeEditable === false || !state.hasSheet,
            gridLayout: { row: 1, column: state.persistentHistory?.available ? 8 : 6, rowSpan: 2, showLabel: true } }),
          button(OFFICE_HISTORY_COMMANDS.sheets, '历史记录', { icon: History, titleKey: 'sheets-history-ui.loader.panel.title', order: 100, hidden: !state.persistentHistory?.available,
            disabled: !state.hasSheet || state.persistentHistory?.disabled !== false, showLabel: true,
            params: state.persistentHistory?.unitId ? { unitId: state.persistentHistory.unitId } : undefined,
            gridLayout: { row: 1, column: 5, rowSpan: 2, columnSpan: 2, showLabel: true } }),
        ] },
      ],
    },
    {
      id: 'insert', title: '插入', order: 10, groups: [
        { id: 'media', title: '媒体', order: 10, items: [
          { id: 'sheet.menu.image', title: '图片', type: 'menu', icon: Image, order: 0,
            disabled: !state.hasSheet || state.imageEditable === false, gridLayout: { row: 1, column: 1, rowSpan: 2, showLabel: true }, children: [
              button(SHEET_IMAGE_COMMANDS.insertFloat, '浮动图片', { icon: ImagePlus, disabled: !state.hasSheet || state.imageEditable === false }),
              button(SHEET_IMAGE_COMMANDS.insertCell, '单元格图片', { icon: Image, disabled: !state.hasSheet || state.chartSheet === true || state.imageEditable === false }),
            ] },
          button('sheet.operation.insert-hyperlink', '超链接', { icon: Link, order: 1, shortcut: 'Ctrl+K', showLabel: true, disabled: !state.hasSheet || state.chartSheet === true || !state.hyperlinkAvailable, gridLayout: { row: 1, column: 2, rowSpan: 2, showLabel: true } }),
          button(SHEET_CELL_THREAD_COMMANDS.togglePanel, '打开评论', { icon: MessageSquare, order: 2, disabled: !state.hasSheet || !state.commentPanel?.available,
            activated: state.commentPanel?.open === true, gridLayout: { row: 1, column: 3, showLabel: true } }),
          button(SHEET_CELL_THREAD_COMMANDS.add, '添加评论', { icon: SquarePen, order: 2.1, shortcut: 'Ctrl+Alt+M', disabled: !state.hasSheet || !state.cellThread?.editable,
            gridLayout: { row: 2, column: 3, showLabel: true } }),
          sheetShapeInsertRibbonItem(state.hasSheet && (state.shapeControl?.editable ?? state.imageEditable !== false)),
          { ...button('sheet.operation.insert-chart', '图表', { icon: ChartNoAxesCombined, order: 4, hidden: state.chartSheet,
            disabledReason: !state.chartAvailable && !state.chartInsertAvailable ? '图表需要绑定到已打开的工作簿' : undefined,
            disabled: !state.hasSheet || !(state.chartInsertAvailable ?? state.chartAvailable) }), type: 'menu', children: chartTypeSelectOptions().map(({ label, value }) =>
              button(`sheet.menu.insert-chart.${value}`, label, { commandId: 'sheet.operation.insert-chart', params: value, disabled: !state.hasSheet || !(state.chartInsertAvailable ?? state.chartAvailable) })) },
          { id: 'sheet.menu.change-chart-type', commandId: 'sheet.command.update-chart', type: 'select', title: '更改图表类型',
            icon: ChartNoAxesCombined, order: 4, hidden: !state.chartSheet,
            disabled: !state.chartTypeTarget || state.chartTypeTarget.disabled,
            value: state.chartTypeTarget ? resolveChartType(state.chartTypeTarget.type).value : null,
            options: chartTypeSelectOptions(), width: 150,
            valueParams: value => state.chartTypeTarget ? { unitId: state.chartTypeTarget.unitId, chartId: state.chartTypeTarget.chartId,
              expectedRevision: state.chartTypeTarget.revision, patch: { type: value } } : undefined },
          button('sheet.operation.open-sparkline-selector', '迷你图', { icon: ChartLine, order: 5, disabled: !state.hasSheet || state.chartSheet === true || !(state.sparklineAvailable ?? state.chartAvailable) }),
        ] },
        { id: 'cells', title: '单元格', order: 20, items: [
          { ...quick('sheet.operation.quick-data-validation.checkbox', '复选框', 'checkbox', SquareCheck), type: 'split', children: [
            quick('sheet.menu.quick-validation.set-checkbox', tr('sheet.validation.quick.set-checkbox', '设置复选框'), 'checkbox'),
            quick('sheet.menu.quick-validation.clear-checkbox', tr('sheet.validation.quick.clear-checkbox', '清除复选框'), 'clear-checkbox'),
          ] },
          { id: 'sheet.operation.quick-data-validation.dropdown', type: 'menu', title: '下拉列表', icon: ListFilter, disabled: quickDisabled,
            popupComponent: QuickDropdownPicker, popupCommandId: 'sheet.operation.quick-data-validation',
            popupProps: { presets, editDropdown, clearDropdown, title: tr('sheet.validation.quick.presets', '下拉预设') }, children: [
              ...presets.map(p => quick(`sheet.menu.quick-validation.${p.id}`, p.values.join(' / '), p.id)),
              quick('sheet.menu.quick-validation.edit-dropdown', editDropdown, 'edit-dropdown'),
              quick('sheet.menu.quick-validation.clear-dropdown', clearDropdown, 'clear-dropdown'),
            ] },
          { ...quick('sheet.operation.quick-data-validation.date', '日期', 'date', CalendarDays), type: 'split', children: [
            quick('sheet.menu.quick-data-validation.date', '日期', 'date', CalendarDays),
            quick('sheet.operation.quick-data-validation.date-time', '日期和时间', 'date-time', CalendarDays),
            quick('sheet.menu.quick-validation.edit-date', tr('sheet.validation.quick.edit-date', '编辑日期规则'), 'edit-date'),
            quick('sheet.menu.quick-validation.clear-date', tr('sheet.validation.quick.clear-date', '移除日期规则'), 'clear-date'),
          ] },
          { ...button(dataBar, dataBarLabel, { icon: ChartNoAxesColumnIncreasing, order: 3, disabled: quickConditionalDisabled,
            params: {}, activated: state.quickConditional?.hasDataBar }), type: 'split', children: [
            button(`${dataBar}.default`, dataBarLabel, { commandId: dataBar, params: {}, disabled: quickConditionalDisabled, activated: state.quickConditional?.hasDataBar }),
            button(`${dataBar}.new`, newConditionalLabel, { commandId: newConditional, params: 'dataBar', disabled: quickConditionalDisabled }),
            button(`${dataBar}.clear`, clearConditionalLabel, { commandId: clearConditional, params: { types: ['dataBar'] }, disabled: quickConditionalDisabled || !state.quickConditional?.canClearDataBar }),
          ] },
          { ...button(iconSet, iconSetLabel, { icon: Star, order: 4, disabled: quickConditionalDisabled,
            params: { iconSet: QUICK_CONDITIONAL_ICON_SETS[0] }, activated: state.quickConditional?.hasIconSet }), type: 'split', children: [
            ...QUICK_CONDITIONAL_ICON_SETS.map(preset => button(`${iconSet}.${preset}`, quickIconSetStyles[preset].label, {
              commandId: iconSet, icon: quickIconSetStyles[preset].icon, disabled: quickConditionalDisabled,
              params: { iconSet: preset }, activated: state.quickConditional?.activeIconSet === preset,
            })),
            button(`${iconSet}.new`, newConditionalLabel, { commandId: newConditional, params: 'iconSet', disabled: quickConditionalDisabled }),
            button(`${iconSet}.clear`, clearConditionalLabel, { commandId: clearConditional, params: { types: ['iconSet'] }, disabled: quickConditionalDisabled || !state.quickConditional?.canClearIconSet }),
          ] },
        ] },
        { id: 'shape-objects', title: '其他', order: 30, items: [sheetShapeObjectRibbonItem(state.shapeControl?.editable ?? state.hasSheet)] },
      ],
    },
    {
      id: 'data', title: '数据', order: 30, groups: [
        { id: 'organization', title: '数据整理', order: 10, items: [
          { id: 'sheet.menu.sort', type: 'menu', title: '排序', icon: ArrowDownWideNarrow, order: 0, disabled: !state.hasSheet || state.dataRangeEditable === false, gridLayout: { row: 1, column: 1 }, children: [
            button('sheet.command.sort-ascending', '升序', { icon: ArrowUpAZ, params: { extendSelection: false }, disabled: !state.canSort, disabledReason: '请选择一个可编辑的数据区域或单元格' }),
            button('sheet.command.sort-ascending-extended', '扩展选定区域升序', { commandId: 'sheet.command.sort-ascending', params: { extendSelection: true }, icon: ArrowUpAZ, disabled: !state.hasSheet || state.dataRangeEditable === false }),
            button('sheet.command.sort-descending', '降序', { icon: ArrowDownAZ, params: { extendSelection: false }, disabled: !state.canSort, disabledReason: '请选择一个可编辑的数据区域或单元格' }),
            button('sheet.command.sort-descending-extended', '扩展选定区域降序', { commandId: 'sheet.command.sort-descending', params: { extendSelection: true }, icon: ArrowDownAZ, disabled: !state.hasSheet || state.dataRangeEditable === false }),
            button('sheet.operation.open-data-panel', '自定义排序', { params: 'sort', icon: ArrowDownWideNarrow, disabled: !state.hasSheet || state.dataRangeEditable === false }),
          ] },
          { ...button('sheet.data.filter', '筛选', { commandId: 'sheet.command.toggle-auto-filter', icon: Filter, order: 1, showLabel: true, activated: state.filterEnabled, disabled: !state.filterCanToggle, disabledReason: translate?.('sheet.filter.select-range', '请选择包含标题行和数据行的区域后再启用筛选'), gridLayout: { row: 2, column: 1 } }), type: 'split', children: [
            button('sheet.menu.filter.clear', '清除筛选', { commandId: 'sheet.command.clear-filter', icon: FilterX, disabled: !state.filterHasCriteria || (state.filterCriteriaEditable ?? state.dataRangeEditable) === false }),
            button('sheet.menu.filter.reapply', '重新应用', { commandId: 'sheet.command.reapply-filter', disabled: !state.filterHasCriteria || (state.filterCriteriaEditable ?? state.dataRangeEditable) === false }),
            button('sheet.menu.filter.panel', '筛选条件', { commandId: 'sheet.operation.open-data-panel', params: 'filter', disabled: !state.filterEnabled || (state.filterPanelEditable ?? state.dataRangeEditable) === false }),
          ] },
          button(SHEET_TABLE_COMMANDS.openSelector, '创建表格', { icon: TableProperties, order: 2,
            disabled: !state.hasSheet || state.tableAvailable === false || state.tableEditable === false || state.drawingFocused === true,
            gridLayout: { row: 1, column: 2 } }),
          createSheetOutlineRibbonItem(outlineContext),
          button('sheet.operation.open-text-to-columns', '文本分列', { icon: TableCellsSplit, showLabel: true, order: 10,
            disabled: !state.hasSheet || state.textToColumnsCanOpen !== true,
            disabledReason: '请选择一个可读写的单列区域，并结束单元格编辑', gridLayout: { row: 1, column: 3, showLabel: true } }),
          button('sheet.operation.open-remove-duplicates', '删除重复项', { icon: CopyMinus, showLabel: true, order: 11,
            disabled: !state.hasSheet || state.removeDuplicatesCanOpen !== true,
            disabledReason: '请选择一个可读写的数据区域，并结束单元格编辑', gridLayout: { row: 2, column: 3, showLabel: true } }),
          button('sheet.operation.open-goal-seek', '单变量求解', { icon: Goal, showLabel: true, order: 12,
            disabled: !state.hasSheet || state.goalSeekCanOpen !== true, disabledReason: '请选择一个可读单元格，并结束编辑',
            gridLayout: { row: 1, column: 4, showLabel: true } }),
          button('sheet.operation.open-solver', '规划求解', { icon: Waypoints, showLabel: true, order: 13,
            disabled: !state.hasSheet || state.solverCanOpen !== true, disabledReason: '请选择一个可读单元格，并结束编辑',
            gridLayout: { row: 2, column: 4, showLabel: true } }),
          button('sheet.operation.open-text-import', '从文本/CSV 导入', { icon: FileInput, showLabel: true, order: 14,
            disabled: !state.hasSheet || state.textImportCanOpen !== true, disabledReason: '请选择可读写的目标区域，并结束编辑',
            gridLayout: { row: 1, column: 5, showLabel: true } }),
          button('sheet.operation.open-xml-import', '从 XML 导入', { icon: FileCode2, showLabel: true, order: 15,
            disabled: !state.hasSheet || state.xmlImportCanOpen !== true, disabledReason: '请选择可读工作表，并结束编辑',
            gridLayout: { row: 2, column: 5, showLabel: true } }),
          button(WORKBOOK_EXTERNAL_LINK_COMMANDS.open, '工作簿链接', { icon: Link, showLabel: true, order: 16,
            disabled: !state.hasSheet || state.externalLinksCanOpen !== true, disabledReason: '当前权限、输入状态或打开的弹窗不允许管理链接。',
            gridLayout: { row: 1, column: 6, showLabel: true } }),
          ...(state.legacyQueryVisible ? [button(OPEN_SHEET_LEGACY_QUERY_OPERATION, '旧版查询表', { icon: DatabaseZap, showLabel: true, order: 17,
            disabled: !state.legacyQueryCanOpen, disabledReason: '请关闭其他数据工具并结束编辑。',
            gridLayout: { row: 2, column: 6, showLabel: true } })] : []),
          ...outlineItems,
        ] },
        { id: 'rules', title: '规则', order: 20, items: [
          { id: 'sheet.menu.data-validation', type: 'menu', title: '数据验证', icon: ClipboardCheck, disabled: quickDisabled, gridLayout: { row: 1, column: 1 }, children: [
            button('sheet.operation.open-data-validation', tr('sheet.validation.manage-rules', '管理验证规则'), { disabled: quickDisabled, activated: state.validationPanelOpen }),
            button('sheet.operation.add-data-validation', tr('sheet.validation.add', '添加规则'), { disabled: quickDisabled }),
          ] },
          { id: newConditional, type: 'menu', title: '条件格式', icon: ChartColumnIncreasing,
            disabled: quickConditionalDisabled, order: 1, gridLayout: { row: 2, column: 1 }, children: [
              button(`${newConditional}.highlight`, '突出显示单元格规则', { commandId: newConditional, params: 'highlightCell', disabled: quickConditionalDisabled }),
              button(`${newConditional}.rank`, '排名和平均值规则', { commandId: newConditional, params: 'top10', disabled: quickConditionalDisabled }),
              button(`${newConditional}.formula`, '公式规则', { commandId: newConditional, params: 'expression', disabled: quickConditionalDisabled }),
              button(`${newConditional}.color-scale`, '色阶规则', { commandId: newConditional, params: 'colorScale', disabled: quickConditionalDisabled }),
              button(`${newConditional}.data-bar`, '数据条规则', { commandId: newConditional, params: 'dataBar', disabled: quickConditionalDisabled }),
              button(`${newConditional}.icon-set`, '图标集规则', { commandId: newConditional, params: 'iconSet', disabled: quickConditionalDisabled }),
              button(`${newConditional}.manage`, '管理条件格式', { commandId: newConditional, disabled: quickConditionalDisabled }),
              button(`${newConditional}.create`, newConditionalLabel, { commandId: newConditional, params: 'create', disabled: quickConditionalDisabled }),
              button(`${newConditional}.clear-range`, clearConditionalLabel, { commandId: clearConditional, params: {}, disabled: quickConditionalDisabled || !state.quickConditional?.canClearRange }),
              button(`${newConditional}.clear-worksheet`, '清除工作表的规则', { commandId: QUICK_CONDITIONAL_FORMAT_COMMANDS.clearWorksheet, params: {}, disabled: quickConditionalDisabled || quickConditionalWorksheetDisabled || !state.quickConditional?.canClearWorksheet }),
            ] },
        ] },
        { id: 'pivot', title: '分析', order: 30, items: [
          button(SHEET_PIVOT_CHART_UI_COMMANDS.selectPivotTableRange, '数据透视表', {
            titleKey: 'items.sheet.operation.open-pivot', icon: Table2, showLabel: true, order: 0,
            disabled: !state.hasSheet || !(state.pivotTableInsertAvailable ?? state.chartAvailable), gridLayout: { row: 1, column: 1, showLabel: true },
          }),
          ...(state.pivotChartHasSource ? [button(SHEET_PIVOT_CHART_UI_COMMANDS.insert, '数据透视图', {
            titleKey: 'sheet.pivot-chart.insert', icon: ChartNoAxesCombined, showLabel: true, order: 1, disabled: !state.pivotChartAvailable,
            gridLayout: { row: 2, column: 1, showLabel: true },
          })] : [{ id: 'sheet.pivot-chart.insert', commandId: SHEET_PIVOT_CHART_UI_COMMANDS.insert, type: 'menu' as const,
            title: '数据透视图', titleKey: 'sheet.pivot-chart.insert', icon: ChartNoAxesCombined, showLabel: true, order: 1,
            disabled: !state.pivotChartAvailable, gridLayout: { row: 2, column: 1, showLabel: true }, children: [
              button('sheet.pivot-chart.insert.withPivotTable', '插入数据透视表和数据透视图', { commandId: SHEET_PIVOT_CHART_UI_COMMANDS.insert,
                titleKey: 'sheet.pivot-chart.with-pivot-table', params: { mode: 'withPivotTable' }, disabled: !state.pivotChartWithTableAvailable }),
              button('sheet.pivot-chart.insert.chartOnly', '仅插入数据透视图', { commandId: SHEET_PIVOT_CHART_UI_COMMANDS.insert,
                titleKey: 'sheet.pivot-chart.chart-only', params: { mode: 'chartOnly' }, disabled: !state.pivotChartAvailable }),
            ] }]),
          button('sheet.operation.open-slicer', '切片器', { commandId: 'sheet.operation.open-slicer-insert-dialog', params: { control: 'slicer' }, icon: ListFilter, showLabel: true, order: 2,
            disabled: !state.hasSheet || !(state.slicerAvailable ?? state.chartAvailable), gridLayout: { row: 1, column: 2, showLabel: true } }),
          button('sheet.operation.open-timeline', '时间线', { commandId: 'sheet.operation.open-slicer-insert-dialog', params: { control: 'timeline' }, icon: CalendarDays, showLabel: true, order: 3,
            disabled: !state.hasSheet || !(state.timelineAvailable ?? state.chartAvailable), gridLayout: { row: 2, column: 2, showLabel: true } }),
          button('sheet.operation.open-pivot', '透视表设置', { titleKey: 'sheet.pivot-table.settings', icon: Table2, showLabel: true, order: 4,
            disabled: !state.chartAvailable, gridLayout: { row: 1, column: 3, showLabel: true } }),
          button('sheet.operation.open-pivot-chart', '透视图编辑器', { icon: ChartNoAxesCombined, showLabel: true, order: 5,
            hidden: !state.pivotChartAvailable, disabled: !state.pivotChartAvailable, gridLayout: { row: 2, column: 3, showLabel: true } }),
        ] },
        { id: 'data-tools', title: '工具', order: 50, items: [
          button('sheet.operation.find', '查找', { icon: Search, showLabel: true, shortcut: 'Ctrl+F', disabled: !state.hasSheet || state.findPanelAvailable === false,
            gridLayout: { row: 1, column: 1, rowSpan: 2, columnSpan: 2, showLabel: true } }),
        ] },
      ],
    },
    {
      id: 'formulas', title: '公式', order: 20, groups: [
        { id: 'formula-edit', title: '公式编辑', items: [
          ...functionCategories.map((category, index) => ({
            id: `sheet.operation.open-function.category-${functionCategoryOrder.indexOf(category)}`,
            type: 'menu' as const,
            title: category,
            titleKey: `function-categories.${SHEET_FUNCTION_CATEGORY_KEYS[category]}`,
            icon: functionCategoryIcons[category] ?? FunctionSquare,
            disabled: formulaDisabled,
            gridLayout: index === 0 ? { row: 1, column: 1, rowSpan: 2, showLabel: false } : undefined,
            children: [...(category === '常用与统计' ? SHEET_COMMON_FUNCTION_CATALOG : SHEET_FUNCTION_CATALOG.filter(entry => entry.category === category)).map(entry => button(
              `sheet.function.${category === '常用与统计' ? 'common.' : ''}${entry.name}`,
              entry.name,
              { commandId: SHEET_INSERT_FUNCTION_OPERATION, params: { value: entry.name }, disabled: formulaDisabled,
                ...(entry.name === 'SUM' ? { shortcut: typeof navigator !== 'undefined' && /Mac|iPhone|iPad/u.test(navigator.platform) ? 'Cmd+Alt+=' : 'Alt+=' } : {}) },
            )), ...(index === 0 ? [
              button(SHEET_MORE_FUNCTIONS_OPERATION, '全部函数', { titleKey: 'function-catalog.all', disabled: formulaDisabled || state.functionCatalogAvailable === false }),
              button('sheet.operation.open-function', '插入函数', { icon: FunctionSquare, disabled: formulaDisabled }),
            ] : [])],
          })),
        ] },
        { id: 'calculation-options', title: '计算选项', order: 10, items: [
          button(SHEET_CALCULATION_OPTIONS_OPERATION, '计算选项', { icon: Calculator, showLabel: true,
            disabled: !state.hasSheet || state.calculationOptionsAvailable === false, gridLayout: { row: 1, column: 1, rowSpan: 2, columnSpan: 2, showLabel: true } }),
          { id: 'sheet.command.set-calculation-mode', commandId: 'sheet.command.set-calculation-mode', type: 'select', title: '计算模式', width: 116, disabled: !state.hasSheet, value: state.calculationMode ?? 'automatic', gridLayout: { row: 1, column: 3, rowSpan: 2, columnSpan: 2, width: 116, showLabel: true }, options: [
            { label: '自动', value: 'automatic' }, { label: '手动', value: 'manual' },
          ] },
          button('sheet.operation.start-formula', '编辑公式', { icon: SquarePen, disabled: formulaDisabled, gridLayout: { row: 1, column: 5 } }),
          button('sheet.command.recalculate', '重新计算', { icon: RefreshCw, gridLayout: { row: 2, column: 5 } }),
        ] },
      ],
    },
    {
      id: 'collaboration', title: '协作', order: 35, groups: [
        { id: 'cell-notes', title: '评论与批注', order: 10, items: [
          // web-apps spreadsheet DocumentHolder / Common Comments: the selected cell owns the discussion.
          button(SHEET_CELL_THREAD_COMMANDS.open, state.cellThread?.present ? '查看评论' : '新建评论', {
            icon: MessageSquare, disabled: !state.cellThread?.open, showLabel: true, gridLayout: { row: 1, column: 1, rowSpan: 2, showLabel: true },
          }),
          button(SHEET_CELL_NOTE_COMMANDS.open, state.cellNote?.present ? state.cellNote.editable ? '编辑批注' : '查看批注' : '添加批注', {
            icon: NotebookPen, disabled: !state.cellNote?.open, showLabel: true, gridLayout: { row: 1, column: 2, rowSpan: 2, showLabel: true },
          }),
        ] },
        { id: 'workbook-revisions', title: '修订', order: 20, items: [
          button(WORKBOOK_REVISION_COMMANDS.open, '工作簿修订', { icon: Clock, showLabel: true,
            hidden: !state.workbookReviewAvailable, gridLayout: { row: 1, column: 1, rowSpan: 2, showLabel: true },
          }),
        ] },
      ],
    },
    {
      id: 'view', title: '视图', order: 40, groups: [
        { id: 'display', title: '显示', order: 0, items: [
          { ...button('sheet.command.freeze-selection', '冻结窗格', { icon: Pin, showLabel: true, disabled: state.canEditView === false, gridLayout: { row: 1, column: 1, rowSpan: 2, showLabel: true } }), type: 'menu', children: [
            button('sheet.menu.freeze.selection', `冻结至活动单元格（${frozenRow}行${frozenCol}列）`, { titleKey: 'freeze.freezeCell', titleArgs: [frozenRow, frozenCol], commandId: 'sheet.command.freeze-selection', icon: Pin }),
            button('sheet.command.set-row-frozen', `冻结至第 ${frozenRow} 行`, { titleKey: 'freeze.freezeRow', titleArgs: [frozenRow], icon: Rows3 }),
            button('sheet.command.set-col-frozen', `冻结至第 ${frozenCol} 列`, { titleKey: 'freeze.freezeCol', titleArgs: [frozenCol], icon: Columns3 }),
            button('sheet.command.freeze-first-row', '冻结首行', { icon: PanelTop }),
            button('sheet.command.freeze-first-column', '冻结首列', { icon: PanelLeft }),
            button('sheet.command.unfreeze', '取消冻结', { icon: PinOff, disabled: !state.frozen }),
          ] },
          { id: 'sheet.menu.worksheet-background-image', title: '背景图', type: 'menu', icon: Image, order: .5,
            disabled: !state.hasSheet || state.backgroundImageEditable === false, gridLayout: { row: 1, column: 2, rowSpan: 2, showLabel: true }, children: [
              button(SHEET_IMAGE_COMMANDS.addBackground, '设置背景图', { icon: ImagePlus, disabled: !state.hasSheet || state.backgroundImageEditable === false }),
              button(SHEET_IMAGE_COMMANDS.deleteBackground, '删除背景图', { icon: RemoveFormatting, disabled: !state.hasBackgroundImage || state.backgroundImageEditable === false }),
            ] },
          { id: 'sheet.operation.set-zoom', commandId: SHEET_ZOOM_COMMANDS.fromToolbar, type: 'select', title: '缩放', width: 88, disabled: state.zoomBlocked, value: state.zoom, valueParams: value => ({ value: Number(value) }), gridLayout: { row: 1, column: 3, width: 88, showLabel: true }, options: SHEET_VIEW_ZOOM_PRESETS.map(value => ({ label: `${value}%`, value })) },
          { id: 'sheet.menu.watermark', title: '水印', type: 'menu', icon: Image, order: .75,
            disabled: !state.hasSheet || state.watermarkEditable === false && state.instanceWatermarkResettable !== true, gridLayout: { row: 1, column: 4, rowSpan: 2, showLabel: true }, children: [
              button(SHEET_WATERMARK_COMMANDS.open, '设置水印', { icon: Settings2, disabled: state.watermarkEditable === false }),
              button(SHEET_WATERMARK_COMMANDS.remove, '删除工作簿水印', { icon: RemoveFormatting, disabled: !state.hasWatermark || state.watermarkEditable === false }),
              button(SHEET_INSTANCE_WATERMARK_COMMANDS.reset, '使用工作簿水印', { icon: RotateCcw, hidden: !state.instanceWatermarkOverride, disabled: state.instanceWatermarkResettable === false }),
            ] },
          { ...button('sheet.operation.toggle-crosshair-highlight', '十字高亮', { icon: Crosshair, activated: state.crosshairEnabled, gridLayout: { row: 2, column: 3 } }), type: 'split', swatchColumns: 8, children: [
            ...(state.crosshairPalette ?? sheetCrosshairPalette()).map(({ token, label, color }) => button(`sheet.operation.crosshair-color.${token}`, label, {
              commandId: 'sheet.operation.set-crosshair-highlight-color', params: { value: token }, swatch: color, activated: state.crosshairToken === token,
            })),
          ] },
        ] },
        { id: 'visibility', title: '可见性', order: 10, items: [
          button('sheet.command.toggle-gridlines', '网格线', { icon: Grid2X2, showLabel: true, activated: state.gridlines, disabled: state.canEditView === false, gridLayout: { row: 1, column: 1, showLabel: true } }),
          button('sheet.operation.toggle-fullscreen', state.fullscreen ? '退出全屏' : '全屏', { icon: state.fullscreen ? Minimize : Expand, showLabel: true, activated: state.fullscreen, gridLayout: { row: 2, column: 1, showLabel: true } }),
        ] },
        { id: 'window', title: '窗口', order: 20, items: [
          button(WORKBOOK_WINDOW_COMMANDS.open, '工作簿窗口', { icon: PanelTop, disabled: !state.hasSheet,
            showLabel: true, gridLayout: { row: 1, column: 1, rowSpan: 2, showLabel: true } }),
        ] },
      ],
    },
  ]
  if (state.freehand) tabs.push(createFreehandRibbon('sheet', state.freehand, 12))
  const slicer = state.slicerControl
  if (slicer) tabs.push({
    id: 'slicer-format', title: '切片器格式', contextual: true, order: 100,
    groups: [
      { id: 'slicer-format.styles', title: '样式', order: 0, items: [{
        id: 'sheet.menu.slicer-quick-style', commandId: 'sheet.command.update-slicer-presentation', type: 'menu', title: '快速样式', icon: PaintBucket,
        disabled: !slicer.canConfigure, value: slicer.style ?? '', popupComponent: SlicerQuickStylePicker,
        popupCommandId: 'sheet.command.update-slicer-presentation', popupProps: { slicerId: slicer.id, kind: slicer.type, styleName: slicer.style,
          styleOwner: slicer.styleOwner, expectedRevision: slicer.revision },
        gridLayout: { row: 1, column: 1, rowSpan: 2, showLabel: true },
      }] },
      { id: 'slicer-format.options', title: '选项', order: 1, items: [
        button('sheet.menu.slicer-settings', '切片器设置', { commandId: 'sheet.operation.open-slicer-settings-dialog', icon: Settings2, order: 0,
          hidden: slicer.type !== 'slicer', disabled: !slicer.canConfigure, params: { slicerId: slicer.id, kind: slicer.type }, gridLayout: { row: 1, column: 1, showLabel: true } }),
        button('sheet.menu.timeline-settings', '时间线设置', { commandId: 'sheet.operation.open-slicer-settings-dialog', icon: CalendarDays, order: 1,
          hidden: slicer.type !== 'timeline', disabled: !slicer.canConfigure, params: { slicerId: slicer.id, kind: slicer.type }, gridLayout: { row: 1, column: 1, showLabel: true } }),
        button('sheet.menu.slicer-connections', '报表连接', { commandId: 'sheet.operation.open-slicer-connections-dialog', icon: Link, order: 2,
          hidden: !slicer.supportsConnections, disabled: !slicer.canConfigure, params: { slicerId: slicer.id }, gridLayout: { row: 2, column: 1, showLabel: true } }),
      ] },
    ],
  })
  if (state.shapeControl) tabs.push(createSheetShapeRibbon(state.shapeControl))
  return translate ? localizeRibbon(tabs, 'sheet', translate) : tabs
}
