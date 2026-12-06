import { Eraser, Highlighter, MousePointer2, Pen } from 'lucide-vue-next'
import type { RibbonItem, RibbonTab } from './ribbon-schema.ts'
import FreehandPenOptions from './FreehandPenOptions.vue'
import { FREEHAND_MAX_WIDTH, FREEHAND_MIN_WIDTH, type FreehandStyle, type FreehandTool } from '../../features/drawing-groups/freehand-stroke.ts'

export interface FreehandRibbonState {
  tool: FreehandTool
  editable: boolean
  styles: Record<FreehandStyle['tool'], FreehandStyle>
}

export function freehandRibbonCommands(product: 'sheet' | 'doc') {
  return { mode: product + '.operation.freehand-tool', style: product + '.operation.freehand-style' }
}

export function defaultFreehandStyles(): FreehandRibbonState['styles'] {
  return {
    pen: { tool: 'pen', color: '#202124', width: 2 },
    highlighter: { tool: 'highlighter', color: '#facc15', width: 12 },
  }
}

export function freehandToolFromInput(input: unknown): FreehandTool | undefined {
  if (!input || typeof input !== 'object' || !('tool' in input)) return
  const tool = input.tool
  if (tool === 'select' || tool === 'pen' || tool === 'highlighter' || tool === 'eraser') return tool
}

export function freehandStyleFromInput(input: unknown, styles: FreehandRibbonState['styles']): FreehandStyle | undefined {
  const tool = freehandToolFromInput(input)
  if (tool !== 'pen' && tool !== 'highlighter') return
  const { color, width } = input as { color?: unknown; width?: unknown }
  if (color !== undefined && (typeof color !== 'string' || !/^#[a-f\d]{6}$/i.test(color))) return
  if (width !== undefined && (typeof width !== 'number' || !Number.isFinite(width) || width < FREEHAND_MIN_WIDTH || width > FREEHAND_MAX_WIDTH)) return
  return { tool, color: color ?? styles[tool].color, width: width ?? styles[tool].width }
}

// ONLYOFFICE 9.4 DrawingOperations.htm: select, pen, highlighter and whole-stroke eraser.
export function createFreehandRibbon(product: 'sheet' | 'doc', state: FreehandRibbonState, order: number): RibbonTab {
  const commands = freehandRibbonCommands(product)
  const tools = [
    ['select', '选择', MousePointer2], ['pen', '笔', Pen],
    ['highlighter', '荧光笔', Highlighter], ['eraser', '橡皮擦', Eraser],
  ] as const
  const items: RibbonItem[] = tools.map(([tool, title, icon], index) => {
    const style = tool === 'pen' || tool === 'highlighter' ? state.styles[tool] : undefined
    return {
      id: commands.mode + '.' + tool, type: style ? 'split' : 'button', title, icon,
      commandId: commands.mode, params: { tool }, activated: state.tool === tool,
      disabled: !state.editable && tool !== 'select', showLabel: true,
      gridLayout: { row: 1, column: index + 1, rowSpan: 2, showLabel: true },
      ...(style ? { iconColor: style.color, popupComponent: FreehandPenOptions, popupCommandId: commands.style, popupProps: { style } } : {}),
    }
  })
  return { id: 'draw', title: '绘图', order, groups: [{ id: 'ink', title: '笔迹', order: 0, items }] }
}
