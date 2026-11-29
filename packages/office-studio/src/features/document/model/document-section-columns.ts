import type { DocumentSectionSetup } from '../../../domain/model'

export type DocumentSectionColumn = NonNullable<DocumentSectionSetup['columnProperties']>[number]

export function validateDocumentSectionColumns(columns: readonly DocumentSectionColumn[]): void {
  if (!Array.isArray(columns) || !columns.length || columns.length > 45) throw new RangeError('分节栏数量须为 1 到 45。')
  for (const column of columns) if (!column || typeof column !== 'object' || Array.isArray(column)
    || !Number.isFinite(column.width) || column.width <= 0 || column.width > 1e6
    || !Number.isFinite(column.paddingEnd) || column.paddingEnd < 0 || column.paddingEnd > 1e6) throw new RangeError('分节栏宽须为正数，栏间距须为非负有限尺寸。')
}

/** Fixed v1.6.0 section.ts::_fitColumnProperties: widths keep their requested
 * size when possible; only spacing consumes remaining room, then widths scale. */
export function documentSectionColumns(setup: Pick<DocumentSectionSetup, 'columnProperties' | 'columnCount' | 'columnGap'>, available: number): DocumentSectionColumn[] {
  if (!Number.isFinite(available) || available <= 0) throw new RangeError('分节栏需要正的有限内容宽度。')
  if (setup.columnProperties) {
    validateDocumentSectionColumns(setup.columnProperties)
    const total = setup.columnProperties.reduce((sum, column) => sum + column.width, 0)
    if (total > available) return setup.columnProperties.map(column => ({ width: column.width / total * available, paddingEnd: 0 }))
    const gaps = setup.columnProperties.map((column, index) => index + 1 === setup.columnProperties!.length ? 0 : column.paddingEnd)
    const sum = gaps.reduce((sum, gap) => sum + gap, 0), budget = available - total, scale = sum > budget && sum > 0 ? budget / sum : 1
    return setup.columnProperties.map((column, index) => ({ width: column.width, paddingEnd: gaps[index]! * scale }))
  }
  const count = setup.columnCount ?? 1, gap = setup.columnGap ?? 18, content = available - gap * (count - 1)
  if (!Number.isInteger(count) || count < 1 || count > 45 || !Number.isFinite(gap) || gap < 0 || content <= 0) throw new RangeError('分节栏与间距需要保留正的内容宽度。')
  return Array.from({ length: count }, (_, index) => ({ width: content / count, paddingEnd: index + 1 === count ? 0 : gap }))
}
