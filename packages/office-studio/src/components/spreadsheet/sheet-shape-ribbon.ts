import { ArrowDown, ArrowUp, ChevronsDown, ChevronsUp, FlipHorizontal2, FlipVertical2, Layers, Palette, Settings2, Shapes, SquareMousePointer, TextCursorInput } from 'lucide-vue-next'
import type { RibbonItem, RibbonTab } from '../../platform/ribbon/ribbon-schema.ts'
import type { SheetDrawingShapeDTO } from '../../domain/sheet-drawings.ts'
import { SHEET_SHAPE_COMMANDS } from '../../api/sheet-shape-commands.ts'
import { SHEET_DRAWING_GROUP_COMMAND_IDS } from '../../features/drawing-groups/index.ts'
import SheetShapePicker from './SheetShapePicker.vue'
import SheetShapeRibbonControl from './SheetShapeRibbonControl.vue'
import SheetSmartArtRibbonControl from './SheetSmartArtRibbonControl.vue'

export interface SheetShapeRibbonState { editable: boolean; shape?: SheetDrawingShapeDTO; toolbarVisible: boolean }
export function sheetShapeInsertRibbonItem(editable: boolean): RibbonItem { return { id: SHEET_SHAPE_COMMANDS.menuInsert, type: 'menu', title: '形状', icon: Shapes, order: 3, disabled: !editable, popupComponent: SheetShapePicker, popupCommandId: SHEET_SHAPE_COMMANDS.menuInsert, popupProps: { allowSmartArt: true } } }
export function sheetShapeObjectRibbonItem(editable: boolean): RibbonItem { return { id: SHEET_SHAPE_COMMANDS.objects, commandId: SHEET_SHAPE_COMMANDS.objects, type: 'button', title: '图层', titleKey: 'drawing-ui.objectListPanel.title', icon: Layers, order: 0, disabled: !editable, showLabel: true, gridLayout: { row: 1, column: 1, rowSpan: 2, showLabel: true } } }
export function createSheetShapeRibbon(state: SheetShapeRibbonState): RibbonTab {
  const shape = state.shape, params = shape ? { shapeId: shape.id } : {}, button = (id: string, title: string, icon: RibbonItem['icon'], row: number, column: number, extra: Partial<RibbonItem> = {}): RibbonItem => ({ id, commandId: id, type: 'button', title, icon, params, disabled: !state.editable, gridLayout: { row, column }, ...extra }),
    control = (id: string, mode: 'style' | 'text' | 'formula'): RibbonItem => ({ id, type: 'button', title: mode === 'style' ? '形状样式' : mode === 'text' ? '文字' : '公式', inlineComponent: SheetShapeRibbonControl, popupProps: { mode, shape }, disabled: !state.editable, gridLayout: { row: 1, column: 1, rowSpan: 2 } }),
    arrange = (id: string, title: string, icon: RibbonItem['icon'], value: string, row: number, column: number) => button(id, title, icon, row, column, { commandId: SHEET_DRAWING_GROUP_COMMAND_IDS.arrange, params: { selection: shape ? [{ kind: 'shape', id: shape.id }] : [], arrangeType: value } })
  if (shape?.shapeData?.smartArt) return { id: 'office-studio.ribbon.smart-art-design', title: 'SmartArt 设计', order: 100, contextual: true, groups: [
    ...(['create', 'layout', 'style', 'reset'] as const).map((mode, index) => ({ id: `smart-art-${mode}`, title: ['创建图形', '布局', '样式', '重置'][index], order: index, items: [{ id: `office-studio.smart-art.${mode}-control`, type: 'button' as const, title: ['创建图形', '布局', '样式', '重置'][index]!, inlineComponent: SheetSmartArtRibbonControl, popupProps: { mode, shape }, disabled: !state.editable, gridLayout: { row: 1, column: 1, rowSpan: 2 } }] })),
    { id: 'smart-art-advanced', title: '高级', order: 4, items: [button(SHEET_SHAPE_COMMANDS.format, '设置格式', Settings2, 1, 1, { showLabel: true }), button(SHEET_SHAPE_COMMANDS.floating, '浮动工具栏', SquareMousePointer, 2, 1, { activated: state.toolbarVisible, showLabel: true })] },
  ] }
  return { id: 'sheets-shape-ui.ribbon.shape-format', title: '形状格式', order: 100, contextual: true, hidden: !shape, groups: [
    { id: 'shape-quick-styles', order: 0, title: '形状', items: [
      { id: SHEET_SHAPE_COMMANDS.quickStyle, type: 'menu', title: '快速样式', icon: Palette, disabled: !state.editable, gridLayout: { row: 1, column: 1, showLabel: true }, popupComponent: SheetShapeRibbonControl, popupProps: { mode: 'quick', shape } },
      { id: SHEET_SHAPE_COMMANDS.changeType, type: 'menu', title: '更改形状', icon: Shapes, disabled: !state.editable || !!shape?.shapeData?.connector, gridLayout: { row: 2, column: 1, showLabel: true }, popupComponent: SheetShapePicker, popupCommandId: SHEET_SHAPE_COMMANDS.changeType, popupProps: { excludeLines: true } },
    ] },
    { id: 'shape-style', order: 1, title: '样式', items: [control('sheets-shape-ui.ribbon.shape-format.style-control', 'style')] },
    { id: 'shape-text', order: 2, title: '文字', items: [control('sheets-shape-ui.ribbon.shape-format.text-control', 'text')] },
    { id: 'shape-arrange', order: 3, title: '排列', items: [
      button('sheet.menu.shape.flip-horizontal', '水平翻转', FlipHorizontal2, 1, 1, { commandId: SHEET_SHAPE_COMMANDS.flip, params: { ...params, flipH: true } }),
      button('sheet.menu.shape.flip-vertical', '垂直翻转', FlipVertical2, 2, 1, { commandId: SHEET_SHAPE_COMMANDS.flip, params: { ...params, flipV: true } }),
      arrange('sheet.menu.shape.forward', '前移一层', ArrowUp, 'forward', 1, 2), arrange('sheet.menu.shape.backward', '后移一层', ArrowDown, 'backward', 2, 2),
      arrange('sheet.menu.shape.front', '置于顶层', ChevronsUp, 'front', 1, 3), arrange('sheet.menu.shape.back', '置于底层', ChevronsDown, 'back', 2, 3),
    ] },
    { id: 'shape-formula', order: 4, title: '公式', hidden: !shape?.shapeData?.formulaBinding, items: [control('sheets-shape-ui.ribbon.shape-format.formula-control', 'formula')] },
    { id: 'shape-advanced', order: 5, title: '高级', items: [
      button(SHEET_SHAPE_COMMANDS.format, '设置格式', Settings2, 1, 1, { showLabel: true }),
      button(SHEET_SHAPE_COMMANDS.floating, '浮动工具栏', SquareMousePointer, 2, 1, { activated: state.toolbarVisible, showLabel: true }),
    ] },
  ] }
}
export const sheetShapeTextAction = { id: SHEET_SHAPE_COMMANDS.editText, commandId: SHEET_SHAPE_COMMANDS.editText, type: 'button', title: '编辑文字', icon: TextCursorInput } satisfies RibbonItem
