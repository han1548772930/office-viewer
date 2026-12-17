import { DocBlockType } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentColumnGroup } from '../../../domain/model'
import { DOCUMENT_COLUMN_HORIZONTAL_PADDING, DOCUMENT_COLUMN_MIN_HEIGHT } from './document-structural-blocks'

/** Pure nominal sizes shared by layout and command planners. */
export function documentDecoratedBlockInsets(block: DocumentBlock) {
  const config = block.callout
  return { left: config ? config.paddingLeft + (config.showIcon ? config.iconSize + config.iconGap : 0)
    : block.type === DocBlockType.Code ? block.code?.showLineNumbers ? 44 : 12 : 18,
  right: config?.paddingRight ?? 12, top: config?.paddingTop ?? 8,
  bottom: config?.paddingBottom ?? (block.type === DocBlockType.Code && !block.code?.wrap ? 24 : 8) }
}

export function documentColumnMetrics(group: DocumentColumnGroup) {
  return { horizontalPadding: group.horizontalPadding ?? DOCUMENT_COLUMN_HORIZONTAL_PADDING, minHeight: group.minHeight ?? DOCUMENT_COLUMN_MIN_HEIGHT }
}

export function documentColumnWidths(group: DocumentColumnGroup, available: number): { widths: number[]; gap: number; stacked: boolean } {
  if (!Number.isFinite(available) || available < 0) throw new RangeError('独立栏可用宽度必须是非负有限尺寸。')
  const count = group.columns.length, total = group.columns.reduce((sum, column) => sum + column.widthRatio, 0)
  const availableWidth = Math.max(0, available), gap = group.gap, width = Math.max(0, availableWidth - gap * Math.max(0, count - 1))
  const minimums = group.columns.map(column => column.minWidth ?? 0), minimumTotal = minimums.reduce((sum, minimum) => sum + minimum, 0)
  if (group.responsive === 'stack' && minimumTotal + gap * Math.max(0, count - 1) > availableWidth) {
    return { widths: group.columns.map(() => availableWidth), gap, stacked: true }
  }
  const widths = group.columns.map((column, index) => Math.max(minimums[index]!, width * column.widthRatio / total))
  const overflow = widths.reduce((sum, value) => sum + value, 0) - width
  const shrink = widths.map((value, index) => Math.max(0, value - minimums[index]!)), totalShrink = shrink.reduce((sum, value) => sum + value, 0)
  const applied = Math.min(Math.max(0, overflow), totalShrink)
  if (applied > 0 && totalShrink > 0) for (let index = 0; index < count; index++) widths[index] = widths[index]! - applied * shrink[index]! / totalShrink
  return { widths, gap, stacked: false }
}

export function documentInsetContentWidth(available: number, left: number, right: number): number {
  if (!Number.isFinite(available) || available < 0 || ![left, right].every(value => Number.isFinite(value) && value >= 0)) throw new RangeError('内容区与容器内边距必须为有效尺寸。')
  return Math.max(1, available - left - right)
}

/** Keep the same physical origin when padding has to shrink in a narrow frame. */
export function documentInsetFrame(x: number, width: number, left: number, right: number) {
  const sum = left + right, scale = sum > width - 1 ? Math.max(0, width - 1) / Math.max(1, sum) : 1
  return { x: x + left * scale, width: Math.max(1, width - sum * scale) }
}
