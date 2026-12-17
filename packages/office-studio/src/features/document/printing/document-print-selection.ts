import { DocDrawingKind, DocHostKind } from '../../../domain/document-kinds'
import type { DocumentDrawingRef } from '../../../domain/document-shapes'
import { documentPrintDrawings } from './document-print-drawings'
import { resolveSectionHeaderFooter } from '../services/section-header-footer'
import type { DocumentModel } from '../../../domain/model'
import type { DocumentLayout, LayoutLine, LayoutPageContent, LayoutAuxiliaryContent } from '../layout/document-layout-types'
import { blockAtPoint, runText, clampPoint, findDocumentBlock, orderedSelection, sameTarget, selectionCollapsed, tableForBlock, targetKey, textTargets,
  type DocumentSelection, type TextTarget } from '../model/document-model'
import { documentTableCellsInRange, documentTableGrid } from '../model/document-table-grid'
import { documentTableSelectedBlockIds, resolveDocumentTableViewSelection } from '../model/document-table-selection'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import { documentStoryDisplayToInputOffset, projectDocumentStoryBlocks } from '../model/document-story-blocks'
import { documentTextFieldParagraphs } from '../model/document-text-fields'
import { documentModelForBlockHost, resolveDocumentBlockHost } from '../services/document-block-host'
import { documentDrawingInstanceKey } from '../layout/document-drawing-group-layout'
import type { DocumentShapeLayoutGroup } from '../layout/document-shape-layout'
import { DocumentPrintError, type DocumentPrintOptions } from './document-print-task'

function invalid(): never {
  throw new DocumentPrintError('DOC_PRINT_INVALID_SELECTION', '请选择有效的文字、表格单元格或绘图后再打印。')
}

interface PrintSpan { start: number; end: number; wholeItem?: true; startsBeforeTarget?: true }

const projected = new WeakSet<DocumentLayout>()
export function isDocumentPrintSelectionLayout(layout: DocumentLayout): boolean { return projected.has(layout) }

/** Resolve against the source snapshot, without the editor's nearest-point recovery. */
export function documentPrintSelectionPlan(source: DocumentModel, selection?: DocumentSelection, host?: DocumentAuxiliaryBlockHost, currentPage?: number, drawingSelection?: readonly DocumentDrawingRef[], listSelectionRanges?: readonly DocumentSelection[], drawingInstances?: DocumentPrintOptions['drawingInstances']) {
  const model = host ? documentModelForBlockHost(source, host) : source
  if (host && host.kind !== DocHostKind.Note && (currentPage === undefined || !Number.isSafeInteger(currentPage) || currentPage < 1)) invalid()
  if (drawingInstances !== undefined && drawingSelection === undefined) invalid()
  const drawings = drawingSelection === undefined ? undefined : documentPrintDrawings(source, drawingSelection, host, drawingInstances, currentPage)
  let legacy: { range: PrintSpan; sourceHost: DocumentAuxiliaryBlockHost; target: TextTarget } | undefined
  const cells = new Set<string>(), blocks = new Set<string>(), ranges = new Map<string, PrintSpan>()
  if (listSelectionRanges !== undefined) {
    if (drawings || selection !== undefined || !Array.isArray(listSelectionRanges) || !listSelectionRanges.length
      || host?.kind === DocHostKind.Story && !resolveSectionHeaderFooter(source, host.sectionId).storyContent?.[host.story]?.blocks) invalid()
    const targets = textTargets(model)
    let cursor = 0
    for (const member of listSelectionRanges) {
      if (!member?.anchor || !member.focus || member.tableSelection || member.anchor.offset !== 0 || !sameTarget(member.anchor, member.focus)) invalid()
      while (cursor < targets.length && !sameTarget(targets[cursor]!, member.anchor)) cursor++
      const target = targets[cursor++]
      const block = target && blockAtPoint(model, target)
      if (!block || !target || member.focus.offset !== runText(block.runs).length) invalid()
      ranges.set(targetKey(target), { start: 0, end: member.focus.offset, wholeItem: true })
    }
  } else if (drawings) {
    if (selection !== undefined) invalid()
  } else if (!selection || !selection.anchor || !selection.focus || selectionCollapsed(selection)) invalid()
  else if (selection.tableSelection) {
    const view = resolveDocumentTableViewSelection(model, selection.tableSelection)
    const table = tableForBlock(findDocumentBlock(model, view.tableId)!)!
    const grid = documentTableGrid(table)
    for (const owner of documentTableCellsInRange(grid, view.range)) {
      if (owner.row < view.range.startRow || owner.column < view.range.startColumn
        || owner.row + owner.rowSpan - 1 > view.range.endRow || owner.column + owner.colSpan - 1 > view.range.endColumn) {
        throw new DocumentPrintError('DOC_PRINT_PARTIAL_MERGE', '打印范围只覆盖了部分合并单元格，请选中完整的合并区域。')
      }
      cells.add(owner.cell.id)
    }
    for (const id of documentTableSelectedBlockIds(grid, view.range)) blocks.add(id)
  } else {
    for (const point of [selection.anchor, selection.focus]) {
      if (!Number.isSafeInteger(point.offset) || point.offset < 0) invalid()
      const actual = clampPoint(model, point)
      if (!sameTarget(point, actual) || actual.offset !== point.offset) invalid()
    }
    const { start, end } = orderedSelection(model, selection), targets = textTargets(model)
    const first = targets.findIndex(target => sameTarget(target, start)), last = targets.findIndex(target => sameTarget(target, end))
    if (first < 0 || last < first) invalid()
    if (host?.kind === DocHostKind.Story && !resolveSectionHeaderFooter(source, host.sectionId).storyContent?.[host.story]?.blocks) {
      const view = resolveDocumentBlockHost(source, host)
      const paragraphs = documentTextFieldParagraphs(model)
      const firstParagraph = paragraphs.find(item => item.block.id === (start.cellBlockId ?? start.blockId))
      const lastParagraph = paragraphs.find(item => item.block.id === (end.cellBlockId ?? end.blockId))
      if (firstParagraph && lastParagraph) {
        const projection = projectDocumentStoryBlocks(view.content)
        const from = firstParagraph.absoluteStart + start.offset, to = lastParagraph.absoluteStart + end.offset
        // Field results can be wider than the input placeholder. A boundary at
        // the beginning of the next field must not include that field.
        const range = { start: documentStoryDisplayToInputOffset(projection, from), end: documentStoryDisplayToInputOffset(projection, to) }
        legacy = { range, sourceHost: view.sourceHost, target: targets[first]! }
      }
    }
    for (let i = first; i <= last; i++) {
      ranges.set(targetKey(targets[i]!), { start: i === first ? start.offset : 0, end: i === last ? end.offset : Infinity,
        ...(i > first ? { startsBeforeTarget: true } : {}) })
    }
  }
  const whole: PrintSpan = { start: 0, end: Infinity, wholeItem: true }
  const span = (target: TextTarget) => blocks.has(target.cellBlockId ?? target.blockId) ? whole : ranges.get(targetKey(target))
  return { cells, blocks, span, model, legacy, drawings, host: host && { ...host }, currentPage }

}

/** Materialize only selected source glyphs. Keep original page indexes, margins,
 * bidi positions, clips and actual page sizes for the output renderer. */
export function projectDocumentPrintSelection(layout: DocumentLayout, plan: ReturnType<typeof documentPrintSelectionPlan>): DocumentLayout {
  const selectedGroups = new Map<string, { group: DocumentShapeLayoutGroup; members: Set<string> }>()
  const projectLine = (line: LayoutLine): LayoutLine[] => {
    if (plan.drawings) {
      const glyphs = line.glyphs.filter(glyph => plan.drawings!.glyph(glyph, line))
      if (!glyphs.length) return []
      const result = { ...line, glyphs }
      delete result.marker
      delete result.markerStyle
      delete result.checklist
      delete result.tabBars
      delete result.codeBlock
      delete result.paragraphBorderFrame
      return [result]
    }
    const range = plan.span(line.target)
    if (!range) return []
    const glyphs = line.glyphs.filter(glyph => {
      // A caret carries a UTF-16 offset, not a native ordinal among tied
      // references. Only retain ties strictly inside the source interval or
      // owned by a complete paragraph/cell. Never include other control glyphs.
      if (glyph.note && glyph.end === glyph.offset) {
        return range.wholeItem || (range.startsBeforeTarget || glyph.offset > range.start) && glyph.offset < range.end
      }
      if (glyph.end <= range.start || glyph.offset >= range.end || glyph.end <= glyph.offset) return false
      if (glyph.offset < range.start || glyph.end > range.end) {
        throw new DocumentPrintError('DOC_PRINT_PARTIAL_GLYPH', '选区边界位于一个组合字形内，请调整后再打印。')
      }
      const group = glyph.imageAtom?.group ?? glyph.shapeAtom?.group ?? glyph.chartAtom?.group
      if (group) {
        const selected = selectedGroups.get(group.id) ?? { group, members: new Set<string>() }
        if (glyph.imageAtom) selected.members.add('image:' + glyph.imageAtom.imageId)
        if (glyph.shapeAtom) selected.members.add('shape:' + glyph.shapeAtom.shapeId)
        if (glyph.chartAtom) selected.members.add('chart:' + glyph.chartAtom.chartId)
        selectedGroups.set(group.id, selected)
      }
      return true
    })
    // An empty list paragraph has a visible marker but no text glyphs. An ordinary
    // selection ending at offset zero of the following paragraph must not include it.
    const markerOnly = line.start === 0 && line.end === 0 && range.start === 0 && (line.marker || line.markerStyle?.picture || line.checklist)
      && (range.wholeItem || range.end === Infinity)
    if (!glyphs.length && !markerOnly) return []
    const result = { ...line, glyphs, start: Math.max(line.start, range.start), end: Math.min(line.end, range.end) }
    if (range.start > 0) {
      delete result.marker
      delete result.markerStyle
      delete result.checklist
      delete result.tabBars
      if (result.codeBlock) result.codeBlock = { ...result.codeBlock, numberVisible: false }
    }
    return [result]
  }
  type Content = Pick<LayoutPageContent, 'lines' | 'images' | 'cells'> & Partial<Pick<LayoutAuxiliaryContent, 'dividers' | 'sourceBreaks'>>
  const projectContent = (content: Content, page: number) => {
    const host = plan.host
    const selectedLabel = (owner: LayoutAuxiliaryContent['dividers'][number]) => {
      const label = owner.noteBodyLabel
      if (!label || host?.kind !== DocHostKind.Note || !owner.blockId || !plan.blocks.has(owner.blockId) || owner.page !== page
        || owner.host && !sameDocumentBlockHost(host, owner.host)) return false
      return [label, ...(label.following ?? [])].every(({ glyph: { note } }) => note?.role === 'bodyLabel'
        && note.noteId === host.noteId && note.noteKind === host.noteKind)
    }
    const lines = content.lines.flatMap(projectLine)
    if (plan.drawings && lines.some(line => line.page !== page)) invalid()
    // A logical group may span paragraphs. Its bitmap copies belong to the
    // physical primary glyph, even when several copies share a printed page.
    const groups = new Map<string, Set<string>>()
    for (const line of lines) for (const glyph of line.glyphs) {
      const group = glyph.imageAtom?.group ?? glyph.shapeAtom?.group ?? glyph.chartAtom?.group
      if (group && (group.primaryRef.kind === DocDrawingKind.Image && group.primaryId === glyph.imageAtom?.imageId
        || group.primaryRef.kind === DocDrawingKind.Shape && group.primaryId === glyph.shapeAtom?.shapeId
        || group.primaryRef.kind === DocDrawingKind.Chart && group.primaryId === glyph.chartAtom?.chartId)) {
        const instances = groups.get(group.id) ?? new Set<string>()
        instances.add(documentDrawingInstanceKey(line, glyph))
        groups.set(group.id, instances)
      }
    }
    const images = content.images.filter(image => {
      if (image.listMarkerTarget) {
        if (plan.drawings || image.page !== page) return false
        const range = plan.span(image.listMarkerTarget)
        return !!range && range.start === 0 && (range.end > 0 || range.wholeItem === true)
      }
      if (plan.drawings && !plan.drawings.image(image)) return false
      if (plan.drawings && image.page !== page) invalid()
      if (image.drawingGroupId) {
        const instances = groups.get(image.drawingGroupId)
        return !!instances && (image.groupInstanceKey === undefined || instances.has(image.groupInstanceKey))
      }
      if (plan.drawings) return true
      if (plan.blocks.has(image.blockId)) return true
      if (!image.anchor) return false
      const range = plan.span(image.anchor.target)
      return range && image.anchor.startOffset >= range.start && image.anchor.endOffset <= range.end && image.anchor.endOffset > image.anchor.startOffset
    }).map(image => image.noteBodyLabel && !selectedLabel(image) ? { ...image, noteBodyLabel: undefined } : image)
    const cells = content.cells.filter(cell => cell.cellId && plan.cells.has(cell.cellId) || cell.tableId && plan.blocks.has(cell.tableId))
    // A cell may own a native marker on a zero-sized carrier, including a
    // break before the first text fragment. Keep its physical clip and page.
    const dividers = (content.dividers ?? []).filter(selectedLabel)
    const sourceBreaks = (content.sourceBreaks ?? []).filter(item => item.side === 'before' && selectedLabel(item))
    return { lines, cells, images, dividers, columnSeparators: [], containers: [], tableFragments: [], structureFragments: [], sourceBreaks }
  }
  const pageContent = layout.pageContent.map((content, page) => projectContent(plan.host ? { lines: [], cells: [], images: [] } : content, page))
  const matches = (page: number, host: DocumentAuxiliaryBlockHost) => sameDocumentBlockHost(plan.host, host)
    && (host.kind === DocHostKind.Note || page + 1 === plan.currentPage)
  const auxiliaryContent: LayoutAuxiliaryContent[] = (layout.auxiliaryContent ?? []).flatMap(item => {
    if (!matches(item.page, item.host)) return []
    const selected = projectContent(item, item.page)
    return selected.lines.length || selected.images.length || selected.cells.length || selected.dividers.length || selected.sourceBreaks.length ? [{ ...item, ...selected }] : []
  })
  if (plan.host?.kind === DocHostKind.Story && plan.legacy && !auxiliaryContent.length) {
    const host = plan.host, story = layout.pageHeaderFooters[plan.currentPage! - 1]
    const { sourceHost, target, range } = plan.legacy
    if (story && story.sectionId === host.sectionId && !story.isParityBlank) {
      const original = story.headerStory === host.story && !story.headerBlockLayout ? story.headerLayoutLines
        : story.footerStory === host.story && !story.footerBlockLayout ? story.footerLayoutLines : []
      const lines: LayoutLine[] = original.flatMap(line => {
        const glyphs = line.glyphs.filter(glyph => {
          if (glyph.end <= range.start || glyph.offset >= range.end || glyph.end <= glyph.offset) return false
          if (glyph.offset < range.start || glyph.end > range.end) throw new DocumentPrintError('DOC_PRINT_PARTIAL_GLYPH', '请选择完整的页眉页脚字形或字段。')
          return true
        })
        return glyphs.length ? [{ ...line, page: story.page, host, target, glyphs,
          start: Math.max(line.start, range.start), end: Math.min(line.end, range.end) }] : []
      })
      if (lines.length) auxiliaryContent.push({ x: story.x, y: story.y, width: story.width, height: story.height,
        page: story.page, host, sourceHost, lines, cells: [], images: [], dividers: [], tableFragments: [] })
    }
  }
  const noteDecorations = (layout.noteDecorations ?? []).flatMap(item => {
    if (!matches(item.page, { kind: 'noteDecoration', noteKind: item.noteKind, decoration: item.kind })) return []
    const selected = projectContent(item, item.page)
    return selected.lines.length || selected.images.length || selected.cells.length || selected.dividers.length || selected.sourceBreaks.length ? [{ ...item, ...selected }] : []
  })
  for (const { group, members } of selectedGroups.values()) {
    if (group.images.some(image => !members.has('image:' + image.id)) || group.shapes.some(shape => !members.has('shape:' + shape.id))
      || group.charts.some(chart => !members.has('chart:' + chart.id))) {
      throw new DocumentPrintError('DOC_PRINT_PARTIAL_GROUP', '所选内容仅覆盖部分组合绘图，请选中整组的所有锚点。')
    }
  }
  const output: DocumentLayout = { ...layout, pageContent, lines: pageContent.flatMap(content => content.lines), images: pageContent.flatMap(content => content.images),
    cells: pageContent.flatMap(content => content.cells), auxiliaryContent, noteDecorations, pageHeaderFooters: [],
    dividers: [], columnSeparators: [], headings: [], containers: [], tableFragments: [], sourceBreaks: [], structureFragments: [] }
  plan.drawings?.assertPlaced(output)
  projected.add(output)
  return output
}
