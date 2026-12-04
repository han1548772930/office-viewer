import type { SheetRangeCommandRequest } from '../../compute/sheet-range-protocol.ts'

export type SheetFormatTaskRequest = Extract<SheetRangeCommandRequest, { operation: 'font' | 'layout' | 'numberFormat' | 'textToNumber' }>

export function sheetFormatTaskLabel(request: SheetFormatTaskRequest): string {
  if (request.operation === 'textToNumber') return '文本转数字'
  if (request.operation === 'numberFormat') return request.action.kind === 'decimals' ? request.action.delta === 1 ? '增加小数位' : '减少小数位' : '设置数字格式'
  if (request.operation === 'layout') return request.action.kind === 'protection' ? '设置单元格保护' : request.action.kind === 'horizontal' ? '设置水平对齐' : request.action.kind === 'vertical' ? '设置垂直对齐'
    : request.action.kind === 'rotation' ? '设置文字方向' : request.action.kind === 'shrink' ? '设置缩小字体填充' : '设置文本换行'
  const action = request.action
  if (action.kind === 'mark') return `设置${{ bold: '粗体', italic: '斜体', underline: '下划线', strike: '删除线' }[action.field]}`
  if (action.kind === 'family') return action.value === null ? '重置字体' : '设置字体'
  if (action.kind === 'size') return action.value === null ? '重置字号' : '设置字号'
  if (action.kind === 'size-step') return action.direction === 1 ? '增大字号' : '减小字号'
  if (action.kind === 'script' || action.kind === 'script-toggle') return action.value === null ? '重置上下标' : action.value === 'superscript' ? '设置上标' : action.value === 'subscript' ? '设置下标' : '设置普通基线'
  return action.field === 'color' ? action.value === null ? '重置文字颜色' : '设置文字颜色' : action.value === null ? '清除填充颜色' : '设置填充颜色'
}
export function sheetFormatTaskWork(request: SheetFormatTaskRequest, sourceCellCount: number): { visitedCells: number; maxNewCells: number } {
  if (request.operation === 'textToNumber') return { maxNewCells: 0, visitedCells: sourceCellCount * 2 }
  const area = request.ranges.reduce((sum, range) => sum + (range.endRow - range.startRow + 1) * (range.endCol - range.startCol + 1), 0)
  if (request.operation === 'font') {
    const action = request.action
    const reset = action.kind !== 'size-step' && action.kind !== 'script-toggle' && action.value === null
    const cells = reset ? sourceCellCount : area
    return { maxNewCells: reset ? 0 : area, visitedCells: cells
      + (action.kind === 'mark' && action.value === undefined || action.kind === 'script-toggle' ? area : 0)
      + (action.kind === 'mark' || action.kind === 'color' ? sourceCellCount : 0) }
  }
  if (request.operation === 'layout') return { maxNewCells: area, visitedCells: request.action.kind === 'toggle-wrap' ? area * 2 : area }
  if (request.action.kind === 'cells') return { maxNewCells: request.action.values.length, visitedCells: request.action.values.length * 2 }
  return { maxNewCells: area, visitedCells: request.action.kind === 'decimals' ? area * 2 : area }
}
