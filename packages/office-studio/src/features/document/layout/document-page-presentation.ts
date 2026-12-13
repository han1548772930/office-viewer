import type { DocumentLayout, DocumentPageLayoutType, LayoutFlowLocation, LayoutAuxiliaryContent, LayoutLine,
  LayoutPageHeaderFooter, LayoutRect, LayoutStoryLine, LayoutTableFragment } from './document-layout-types'

export interface DocumentPagePresentationConfig {
  pageLayoutType?: DocumentPageLayoutType
  pageMarginLeft?: number
  pageMarginTop?: number
}

// Fixed Univer 1.6.3 doc.render-controller.ts uses DOC_PAGE_MARGIN = 20 for
// both axes; Liquid.translatePage advances by physical size plus that margin.
const DEFAULT_PAGE_MARGIN = 20
function margin(value: number | undefined): number {
  return value !== undefined && Number.isFinite(value) && value >= 0 ? value : DEFAULT_PAGE_MARGIN
}

/** Physical page presentation only: no re-pagination or changes to author data. */
export function projectDocumentPagePresentation(source: DocumentLayout, config: DocumentPagePresentationConfig = {}): DocumentLayout {
  if (!source.pages.length) return source
  const horizontal = config.pageLayoutType === 'horizontal'
  const marginLeft = margin(config.pageMarginLeft), marginTop = margin(config.pageMarginTop)
  const width = source.pages.reduce((maximum, page) => Math.max(maximum, page.width), 0)
  const height = source.pages.reduce((maximum, page) => Math.max(maximum, page.height), 0)
  let cursor = horizontal ? marginLeft : marginTop
  const shifts = new Map<number, { x: number; y: number }>()
  for (const page of source.pages) {
    // Liquid advances only along the flow axis. Mixed-width pages share their
    // physical left origin; the complete document is centered by sceneOffset.
    const x = horizontal ? cursor : marginLeft
    const y = horizontal ? marginTop : cursor
    shifts.set(page.index, { x: x - page.x, y: y - page.y })
    cursor += horizontal ? page.width + marginLeft : page.height + marginTop
  }
  // Retain shared line/glyph/clip aliases without cloning font runs, resources,
  // shaping data or the model. Every geometry is projected at most once.
  const projected = new WeakMap<object, object>()
  const rect = <T extends LayoutRect>(item: T, page: number): T => {
    const existing = projected.get(item)
    if (existing) return existing as T
    const shift = shifts.get(page) ?? { x: 0, y: 0 }
    const result = { ...item, x: item.x + shift.x, y: item.y + shift.y }
    projected.set(item, result)
    return result
  }
  const clipped = <T extends LayoutRect & { clip?: LayoutRect }>(item: T, page: number): T => {
    const result = rect(item, page)
    if (item.clip) result.clip = rect(item.clip, page)
    const window = (item as Partial<LayoutFlowLocation>).tableViewportBounds
    if (window) {
      const output = result as Partial<LayoutFlowLocation>
      output.tableViewportBounds = { ...window, x: window.x + (shifts.get(page)?.x ?? 0) }
    }
    return result
  }
  const line = <T extends LayoutStoryLine & Partial<Pick<LayoutLine, 'markerStyle' | 'codeBlock'>>>(item: T, page: number): T => {
    const existing = projected.get(item)
    if (existing) return existing as T
    const shift = shifts.get(page) ?? { x: 0, y: 0 }, result = clipped(item, page)
    result.baseline = item.baseline + shift.y
    result.glyphs = item.glyphs.map(glyph => {
      const next = rect(glyph, page)
      if (glyph.imageAtom || glyph.shapeAtom || glyph.chartAtom) {
        next.drawingSourceX ??= glyph.x
        next.drawingSourceY ??= glyph.y
      }
      return next
    })
    if (item.tabBars) result.tabBars = item.tabBars.map(position => position + shift.x)
    const body = item, output = result
    if (body.markerStyle) output.markerStyle = { ...body.markerStyle, x: body.markerStyle.x + shift.x }
    if (body.codeBlock) output.codeBlock = { ...body.codeBlock,
      ...(body.codeBlock.gutterX === undefined ? {} : { gutterX: body.codeBlock.gutterX + shift.x }),
      ...(body.codeBlock.gutterClip ? { gutterClip: rect(body.codeBlock.gutterClip, page) } : {}) }
    return result
  }
  const table = (item: LayoutTableFragment): LayoutTableFragment => {
    const existing = projected.get(item)
    if (existing) return existing as LayoutTableFragment
    const result = clipped(item, item.page), shift = shifts.get(item.page)
    result.rows = item.rows.map(row => ({ ...row, y: row.y + (shift?.y ?? 0) }))
    return result
  }
  const content = <T extends LayoutAuxiliaryContent | NonNullable<DocumentLayout['noteDecorations']>[number]>(item: T): T => {
    const existing = projected.get(item)
    if (existing) return existing as T
    const result = rect(item, item.page)
    result.lines = item.lines.map(value => line(value, item.page))
    result.cells = item.cells.map(value => clipped(value, item.page))
    result.images = item.images.map(value => clipped(value, item.page))
    result.dividers = item.dividers.map(value => clipped(value, item.page))
    result.tableFragments = item.tableFragments.map(table)
    if (item.containers) result.containers = item.containers.map(value => clipped(value, item.page))
    if (item.sourceBreaks) result.sourceBreaks = item.sourceBreaks.map(value => clipped(value, item.page))
    if (item.structureFragments) result.structureFragments = item.structureFragments.map(value => clipped(value, item.page))
    if ('columns' in item && item.columns) (result as LayoutAuxiliaryContent).columns = item.columns.map(value => rect(value, item.page))
    return result
  }
  const story = (item: LayoutPageHeaderFooter): LayoutPageHeaderFooter => {
    const result = rect(item, item.page), shift = shifts.get(item.page)
    result.headerTop = item.headerTop + (shift?.y ?? 0)
    result.footerBottom = item.footerBottom + (shift?.y ?? 0)
    result.headerLayoutLines = item.headerLayoutLines.map(value => line(value, item.page))
    result.footerLayoutLines = item.footerLayoutLines.map(value => line(value, item.page))
    if (item.headerBlockLayout) result.headerBlockLayout = content(item.headerBlockLayout)
    if (item.footerBlockLayout) result.footerBlockLayout = content(item.footerBlockLayout)
    return result
  }
  const lines = source.lines.map(value => line(value, value.page))
  const cells = source.cells.map(value => clipped(value, value.page)), images = source.images.map(value => clipped(value, value.page))
  const dividers = source.dividers.map(value => clipped(value, value.page)), columnSeparators = source.columnSeparators.map(value => clipped(value, value.page))
  const containers = source.containers?.map(value => clipped(value, value.page))
  return { ...source, pageLayoutType: horizontal ? 'horizontal' : 'vertical',
    width: horizontal ? cursor : width + marginLeft * 2, height: horizontal ? height + marginTop * 2 : cursor,
    pages: source.pages.map(page => ({ ...rect(page, page.index), content: rect(page.content, page.index),
      sections: page.sections.map(section => ({ ...rect(section, page.index), columns: section.columns.map(value => rect(value, page.index)) })) })),
    lines, cells, images, dividers, columnSeparators,
    pageContent: source.pageContent.map((bucket, index) => ({ ...bucket,
      lines: bucket.lines.map(value => line(value, source.pages[index]?.index ?? index)),
      cells: bucket.cells.map(value => clipped(value, value.page)), images: bucket.images.map(value => clipped(value, value.page)),
      dividers: bucket.dividers.map(value => clipped(value, value.page)), columnSeparators: bucket.columnSeparators.map(value => clipped(value, value.page)),
      ...(bucket.containers ? { containers: bucket.containers.map(value => clipped(value, value.page)) } : {}) })),
    ...(containers ? { containers } : {}),
    ...(source.tableFragments ? { tableFragments: source.tableFragments.map(table) } : {}),
    ...(source.sourceBreaks ? { sourceBreaks: source.sourceBreaks.map(value => clipped(value, value.page)) } : {}),
    ...(source.structureFragments ? { structureFragments: source.structureFragments.map(value => clipped(value, value.page)) } : {}),
    ...(source.auxiliaryContent ? { auxiliaryContent: source.auxiliaryContent.map(content) } : {}),
    ...(source.noteDecorations ? { noteDecorations: source.noteDecorations.map(content) } : {}),
    pageHeaderFooters: source.pageHeaderFooters.map(story),
    headings: source.headings.map(heading => ({ ...heading, y: heading.y + (shifts.get(heading.page)?.y ?? 0) })),
  }
}
