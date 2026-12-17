import { DocBlockType, DocDrawingKind, DocWrapStyle } from '../../../domain/document-kinds'
import { documentInsetFrame } from '../model/document-structural-geometry'
import {documentChartGlyph} from './document-chart-layout'
import type { DocumentBlock, DocumentCodeConfig } from '../../../domain/model'
import { imageForBlock, tableForBlock, type TextTarget } from '../model/document-model'
import { placeBeforeNoteFloats, documentNoteLabelOverflows, documentNoteLabelBand, documentInlineNotePictureBand, documentDividerMetrics, documentNotePictureMetrics, documentFloatingNoteLabel, measureDocumentNoteImageLabel } from './document-note-image-label'
import { documentTableOuterGap } from './document-table-spacing'
import { documentTableHorizontalOffset } from '../model/document-table-style'
import type { ParagraphListMarker } from '../model/document-lists'
import { codeBlockData } from '../code-blocks/code-blocks'
import { isDocumentStructuredBlock, isDocumentTextBlock } from '../model/document-structural-blocks'
import { documentTextFieldParagraphs } from '../model/document-text-fields'
import { documentQuoteLineColor } from '../model/document-structured-appearance'
import { appendListMarker, documentParagraphTextTabs, measureDocumentImageTextRowSteps, measureDocumentParagraphSteps, paragraphGeometry } from './document-paragraph-layout'
import { documentPhysicalLineHeight, paragraphLineHeight, positionLine } from './document-text-layout'
import { documentPictureInputAnchors, layoutDocumentPictureInputAnchor } from './document-picture-input-anchor'
import { appendDocumentInlineImages, documentImageGroupBox, documentImageObstacle, documentImageWrapBands, positionDocumentImage, type DocumentImageObstacle } from './document-image-layout'
import { documentImageAtom } from '../images/document-image-atom'
import { bindDocumentFloatingShapeOrigins, documentShapeGlyph, positionDocumentFloatingShape, type DocumentFloatingShape } from './document-shape-layout'
import { documentColumnMetrics, documentColumnWidths, documentDecoratedBlockInsets } from './document-structural-layout'
import type { DocumentTextLayoutDisplay, LayoutCell, LayoutContainerDecoration, LayoutDivider, LayoutImage, LayoutLine, LayoutMeasurer, LayoutRect, LayoutFlowLocation } from './document-layout-types'
import type { measureDocumentTable, measureDocumentTableSteps, MeasuredDocumentTable, TableVerticalInterval } from './document-table-measurement'
import type { DocumentBlockSourceContinuation } from './document-block-continuation'
import { completeDocumentLayout, type DocumentPaginationProgress } from './document-layout-types'
import { appendDocumentParagraphBorders, bindDocumentParagraphBorderFrame, documentParagraphBorderPlan } from './document-paragraph-border'
import { appendVerticalTableContent } from './document-table-vertical'
import { alignDocumentCellPages, fixedCellAnchor, translateDocumentLine, translateDocumentRect } from './document-cell-pages'
export { intersectDocumentRect, translateDocumentLine, translateDocumentRect } from './document-cell-pages'

export interface DocumentCellPageBreak { blockId: string; at: number }
export interface DocumentBlockContentMeasurement {
  pageBreaks?: DocumentCellPageBreak[]
  /** Resolved spacing after the last ordinary cell paragraph, excluding borders. */
  trailingParagraphSpace?: number
  hasCellTrailingSpace?: boolean
  height: number
  lines: LayoutLine[]; cells: LayoutCell[]; images: LayoutImage[]; dividers: LayoutDivider[]
  tables: MeasuredDocumentTable[]; containers: LayoutContainerDecoration[]; indivisible: TableVerticalInterval[]
}
export interface DocumentBlockMeasurementOptions {
  width: number
  verticalCell?: {
    direction: 'tbRlV' | 'btLr' | 'tbLrV'
    inline: number
    accepts: (block: DocumentBlock) => boolean
    height: (content: DocumentBlockContentMeasurement, inline: number) => number | undefined
  }
  markers: Map<string, ParagraphListMarker>
  measurer: LayoutMeasurer
  measureTable: typeof measureDocumentTable
  measureTableSteps?: typeof measureDocumentTableSteps
  target?: (blockId: string) => TextTarget
  tableCellId?: string
  hideCellEndMark?: boolean
  storyTables?: boolean
  tableDepth?: number
  nextTableDepth?: number
  maximumObjectHeight?: number
  maximumImageHeight?: number
  /** In a rotated cell an embedded viewport or picture consumes physical cell width. */
  verticalCrossLimit?: number
  display?: DocumentTextLayoutDisplay
  code?: DocumentCodeConfig
  continuation?: DocumentBlockSourceContinuation
}

function emptyMeasurement(): DocumentBlockContentMeasurement {
  return { height: 0, lines: [], cells: [], images: [], dividers: [], tables: [], containers: [], indivisible: [] }
}

function appendColumnPages(output: DocumentBlockContentMeasurement, pages: DocumentBlockContentMeasurement[],
  origin: number, maximum: number): number {
  if (pages.some(page => page.pageBreaks?.length)) {
    alignDocumentCellPages(pages.map(content => ({ content, margin: { top: 0, bottom: 0 } })), maximum, origin)
    const boundaries = pages.flatMap(page => page.pageBreaks ?? []).sort((a, b) => a.at - b.at)
    for (const boundary of boundaries) (output.pageBreaks ??= []).push(boundary)
  }
  let end = origin
  for (const page of pages) {
    end = Math.max(end, page.height)
    for (const line of page.lines) output.lines.push(line)
    for (const image of page.images) output.images.push(image)
    for (const divider of page.dividers) output.dividers.push(divider)
    for (const frame of page.containers) output.containers.push(frame)
    for (const table of page.tables) output.tables.push(table)
    for (const cell of page.cells) output.cells.push(cell)
    for (const interval of page.indivisible) output.indivisible.push(interval)
  }
  return end
}

const assertSpace = (value: number): number => {
  if (!Number.isFinite(value) || value < 0) throw new RangeError('文档内容间距必须是非负 CSS px')
  return value
}

/** Tables and auxiliary hosts share relative block geometry; host addressing is supplied by the caller. */
export function measureDocumentBlockCollections(collections: readonly (readonly DocumentBlock[])[], options: DocumentBlockMeasurementOptions): DocumentBlockContentMeasurement {
  return completeDocumentLayout(measureDocumentBlockCollectionSteps(collections, options))
}

/** Share the same source/layout engine while allowing a long cell or nested container to yield. */
export function* measureDocumentBlockCollectionSteps(collections: readonly (readonly DocumentBlock[])[],
  options: DocumentBlockMeasurementOptions): Generator<DocumentPaginationProgress, DocumentBlockContentMeasurement> {
  const { markers, measurer, display } = options, target = options.target ?? ((blockId: string): TextTarget => ({ blockId }))
  const maximumObjectHeight = options.maximumObjectHeight ?? Number.POSITIVE_INFINITY
  const maximumImageHeight = options.maximumImageHeight ?? maximumObjectHeight
  const output = emptyMeasurement()
  const containerDepth = options.tableDepth === undefined ? {} : { tableDepth: options.tableDepth }
  let cursor = 0
  const rootObstacles: DocumentImageObstacle[] = []
  const appendBlocks = function* (output: DocumentBlockContentMeasurement, blocks: readonly DocumentBlock[], left: number, contentWidth: number, nesting = 0, parentCode?: DocumentCodeConfig,
    obstacles: DocumentImageObstacle[] = [], tableCellEnd = false): Generator<DocumentPaginationProgress, void> {
    if (nesting > 64) throw new RangeError('文档高级块嵌套超过预算。')
    const pictureAnchors = documentPictureInputAnchors(blocks), anchorIds = new Set([...pictureAnchors.values()].map(block => block.id))
    for (let index = 0; index < blocks.length; index++) {
      const paragraph = blocks[index]!
      if (options.continuation?.complete.has(paragraph.id)) continue
      if (anchorIds.has(paragraph.id)) continue
      // Editors, nested tables and multiple columns keep their own physical frames.
      // A decorated band ends at its frame, independently of following plain text.
      const band = options.verticalCell
      if (band && !parentCode && band.accepts(paragraph)) {
        let end = index + 1
        if (!isDocumentStructuredBlock(paragraph)) {
          while (end < blocks.length && !anchorIds.has(blocks[end]!.id)
            && !isDocumentStructuredBlock(blocks[end]!) && band.accepts(blocks[end]!)) end++
        }
        // A picture's empty input block was skipped above. Keep the pair in the
        // same measurement so a neighbouring nested table cannot orphan its caret.
        const begin = pictureAnchors.has(paragraph.id) ? index - 1 : index
        const part = yield* measureDocumentBlockCollectionSteps([blocks.slice(begin, end)], {
          ...options, width: band.inline, verticalCell: undefined, verticalCrossLimit: contentWidth,
          hideCellEndMark: options.hideCellEndMark && tableCellEnd && end === blocks.length,
        })
        const height = band.height(part, band.inline)
        if (height !== undefined) {
          const clip = { x: left, y: cursor, width: contentWidth, height: Math.max(1, height) }
          appendVerticalTableContent(part, output, clip, band.direction, 0, clip)
          cursor += clip.height
          index = end - 1
          continue
        }
      }
      const markerFor = (x: number, width: number) => {
        const count = options.continuation?.noteLabelCounts?.get(paragraph.id) ?? 0
        const source = display?.positionedNoteLabels?.get(paragraph.id)
        const label = measureDocumentNoteImageLabel(display?.leadingLabels?.get(paragraph.id), measurer,
          count ? source?.slice(count) : source, width)
        if (!label || !options.tableCellId || !count && !documentNoteLabelOverflows(paragraph, label, maximumImageHeight)) return label
        for (let index = 0; index + 1 < label.rows; index++) {
          const row = label.row(index), band = documentNoteLabelBand(x, cursor, width, row, obstacles)
          output.dividers.push({ blockId: paragraph.id, tableCellId: options.tableCellId, ...(paragraph.type === DocBlockType.Image ? { noteLabelImageId: paragraph.id } : {}),
            x: band.x, y: band.y, width: 0, height: row.height, page: 0, noteBodyLabel: row.place(0, 0, row.height) })
          output.indivisible.push({ start: band.y, end: band.y + row.height, kind: 'line' })
          cursor += band.height
        }
        return label.row(label.rows - 1)
      }
      const structuralLabel = paragraph.type === DocBlockType.PageBreak || paragraph.type === DocBlockType.ColumnBreak ? markerFor(left, contentWidth) : undefined
      // Cell breaks retain their authored marker on the incoming side. A
      // zero-width carrier keeps the glyph out of the editable line index.
      if (structuralLabel && (paragraph.type === DocBlockType.PageBreak || paragraph.type === DocBlockType.ColumnBreak)) {
        const band = documentNoteLabelBand(left, cursor, contentWidth, structuralLabel, obstacles)
        cursor = band.y
        output.dividers.push({ blockId: paragraph.id, ...(options.tableCellId ? { tableCellId: options.tableCellId } : {}),
          x: band.x, y: cursor, width: 0, height: structuralLabel.height,
          page: 0, noteBodyLabel: structuralLabel.place(0, 0, structuralLabel.height) })
        output.indivisible.push({ start: cursor, end: cursor + structuralLabel.height, kind: 'line' })
        cursor += structuralLabel.height
      }
      if (options.tableCellId && paragraph.type === DocBlockType.PageBreak) {
        // A boundary at the beginning or a second marker without intervening
        // content does not manufacture a blank table fragment.
        const previous = output.pageBreaks?.at(-1)?.at ?? 0
        if (cursor > previous + 1e-6) (output.pageBreaks ??= []).push({ blockId: paragraph.id, at: cursor })
        continue
      }
      const inputAnchor = pictureAnchors.get(paragraph.id), style = inputAnchor?.style ?? paragraph.style
      const resumed = options.continuation?.paragraphs.get(paragraph.id)
      const started = options.continuation?.started.has(paragraph.id) || resumed !== undefined
      const atCellEnd = tableCellEnd && index === blocks.length - 1
      const borderPlan = isDocumentTextBlock(paragraph) ? documentParagraphBorderPlan(blocks, index, display?.paragraphBorderTraditional !== false, atCellEnd) : undefined
      const paragraphStart = cursor
      if (!started) cursor += assertSpace(borderPlan?.spaceBefore ?? style.spaceBefore)
      if (isDocumentStructuredBlock(paragraph)) {
        const top = cursor, firstLine = output.lines.length
        if (paragraph.type === DocBlockType.Columns) {
          const dimensions = documentColumnWidths(paragraph.columns!, contentWidth), metrics = documentColumnMetrics(paragraph.columns!)
          const pages: DocumentBlockContentMeasurement[] = []
          let x = left, placed = false, tallest = top
          for (const [index, column] of paragraph.columns!.columns.entries()) {
            const width = dimensions.widths[index]!
            const inner = documentInsetFrame(dimensions.stacked ? left : x, width, metrics.horizontalPadding, metrics.horizontalPadding)
            if (!dimensions.stacked) x += width + dimensions.gap
            if (started && column.blocks.length && column.blocks.every(child => options.continuation?.complete.has(child.id))) continue
            if (!dimensions.stacked) cursor = top
            else if (placed) cursor += dimensions.gap
            placed = true
            const begin = cursor
            // A sibling's last break must not suppress an earlier one here.
            const page = !dimensions.stacked && options.tableCellId ? emptyMeasurement() : output
            yield* appendBlocks(page, column.blocks, inner.x, inner.width, nesting + 1, parentCode)
            const continued = started && column.blocks.some(child => options.continuation?.started.has(child.id)
              || options.continuation?.complete.has(child.id))
            if (!continued) cursor = Math.max(cursor, begin + metrics.minHeight)
            tallest = Math.max(tallest, cursor)
            if (page !== output) {
              page.height = cursor
              if (page.pageBreaks) page.pageBreaks = page.pageBreaks.filter(item => item.at > begin + 1e-6 && item.at < cursor - 1e-6)
              pages.push(page)
            }
          }
          if (!dimensions.stacked) cursor = pages.length ? appendColumnPages(output, pages, top, maximumObjectHeight) : tallest
          output.containers.push({ blockId: paragraph.id, kind: 'columns', x: left, y: top, width: contentWidth,
            height: Math.max(1, cursor - top), page: 0, first: true, last: true, ...containerDepth,
            columnGroup: { columnIds: paragraph.columns!.columns.map(column => column.id), ...dimensions, ...metrics } })
        } else {
          const config = paragraph.callout, { left: paddingLeft, right: paddingRight, top: paddingTop, bottom: paddingBottom } = documentDecoratedBlockInsets(paragraph)
          const inner = documentInsetFrame(left, contentWidth, paddingLeft, paddingRight)
          if (!started) cursor += paddingTop
          yield* appendBlocks(output, paragraph.children!, inner.x, inner.width, nesting + 1, paragraph.code ?? parentCode, [], atCellEnd)
          cursor += paddingBottom
          output.containers.push({ blockId: paragraph.id, kind: paragraph.type as 'quote' | 'callout' | 'code', x: left, y: top, width: contentWidth,
            height: Math.max(1, cursor - top), page: 0, first: !started, last: true, ...containerDepth, ...(config ? { callout: { ...config } } : {}),
            ...(config && output.lines[firstLine] ? { calloutFirstLineOffset: output.lines[firstLine]!.y - top } : {}),
            ...(paragraph.code ? { codeWrap: paragraph.code.wrap } : {}),
            ...(paragraph.type === DocBlockType.Quote ? { quoteLineColor: documentQuoteLineColor(paragraph) } : {}) })
          if (paragraph.type === DocBlockType.Code) {
            const paragraphs = documentTextFieldParagraphs({ blocks: paragraph.children! }), source = paragraphs.map(value => value.text).join('\n')
            const byId = new Map(paragraphs.map(value => [value.block.id, value]))
            for (const line of output.lines.slice(firstLine)) {
              if (line.codeBlock?.containerId && line.codeBlock.containerId !== paragraph.id) continue
              const value = byId.get(line.target.cellBlockId ?? line.target.blockId)
              if (!value) continue
              const offset = value.absoluteStart + line.start
              line.codeBlock = { language: paragraph.code!.language, lineNumber: 1 + (source.slice(0, offset).match(/\n/g)?.length ?? 0),
                containerId: paragraph.id, sourceOffset: value.absoluteStart, showLineNumbers: paragraph.code!.showLineNumbers,
                numberVisible: offset === 0 || source[offset - 1] === '\n' }
            }
          }
        }
      } else if (paragraph.type === DocBlockType.Table) {
        const nested = options.measureTableSteps
          ? yield* options.measureTableSteps(paragraph, contentWidth, markers, measurer, options.nextTableDepth ?? 0,
            maximumObjectHeight, display, parentCode, options.continuation?.tables.get(paragraph.id))
          : options.measureTable(paragraph, contentWidth, markers, measurer, options.nextTableDepth ?? 0, maximumObjectHeight,
            display, parentCode, options.continuation?.tables.get(paragraph.id))
        const table = tableForBlock(paragraph)!, dx = left + documentTableHorizontalOffset(table, nested.width, contentWidth, display?.paragraphBorderTraditional === true), offsetY = table.style?.offsetY ?? 0
        if (!Number.isFinite(offsetY)) throw new RangeError('表格纵向偏移必须是有限 CSS px')
        if (!started) cursor += Math.max(0, offsetY)
        const traditional = display?.paragraphBorderTraditional === true
        const insetTop = documentTableOuterGap(nested.rowBoxes?.[0], 'top', traditional, !!started)
        const insetBottom = documentTableOuterGap(nested.rowBoxes?.at(-1), 'bottom', traditional, false)
        cursor += insetTop
        // A nested CELL owns its content width, even in modern page mode.
        // Preserve local X relative to each object across later page translations.
        const nestedWidth = contentWidth - (dx - left)
        const windowed = !!options.tableCellId && nestedWidth > 0 && nested.width > nestedWidth
        function withWindow<T extends LayoutRect & Partial<LayoutFlowLocation> & { clip?: LayoutRect }>(item: T): T {
          if (options.storyTables) {
            const clip = item.clip ? { left: item.clip.x - item.x, width: item.clip.width } : { left: 0, width: item.width }
            return { ...item, tableRootId: paragraph.id, tableInnerClip: item.tableInnerClip ?? clip }
          }
          if (!windowed) return item
          const inner = item.tableInnerClip ?? (item.clip ? { left: item.clip.x - item.x, width: item.clip.width }
            : { left: 0, width: item.width })
          return { ...item, tableWindowPath: [paragraph.id, ...(item.tableWindowPath ?? [])], tableInnerClip: inner }
        }
        output.lines.push(...nested.lines.map(line => withWindow(translateDocumentLine(line, dx, cursor))))
        const shifted = <T extends LayoutRect & Partial<LayoutFlowLocation> & { clip?: LayoutRect }>(item: T): T => withWindow({
          ...translateDocumentRect(item, dx, cursor), ...(item.clip ? { clip: translateDocumentRect(item.clip, dx, cursor) } : {}) })
        output.cells.push(...nested.cells.map(shifted)); output.images.push(...nested.images.map(shifted)); output.dividers.push(...nested.dividers.map(shifted))
        output.tables.push(...nested.tables.map(item => ({ ...shifted(item), rows: item.rows.map(row => ({ ...row, y: row.y + cursor })),
          ...(item === nested.tables[0] && insetTop ? { gridInsetTop: insetTop } : {}),
          ...(item === nested.tables[0] && insetBottom ? { gridInsetBottom: insetBottom } : {}),
          ...(windowed && item.tableId === paragraph.id ? { nestedViewportWidth: nestedWidth } : {}) })))
        output.containers.push(...nested.containers.map(shifted))
        if (options.tableCellId && nested.pageBreaks) {
          for (const boundary of nested.pageBreaks) (output.pageBreaks ??= []).push({ ...boundary, at: boundary.at + cursor })
        }
        output.indivisible.push(...nested.indivisible.map(interval => ({ ...interval, start: interval.start + cursor, end: interval.end + cursor,
          ...(interval.firstLineEnd === undefined ? {} : { firstLineEnd: interval.firstLineEnd + cursor }) })))
        cursor += nested.height + insetBottom
      } else if (paragraph.type === DocBlockType.Image) {
        const image = imageForBlock(paragraph)
        if (image) {
          const geometry = inputAnchor && paragraphGeometry(inputAnchor, markers.get(inputAnchor.id), contentWidth, measurer)
          const span = geometry ? geometry.width(0) : contentWidth, indent = geometry?.firstIndent ?? 0
          const label = markerFor(left + indent, span)
          const metrics = documentNotePictureMetrics(image, span, Math.max(1, Math.min(maximumImageHeight, options.verticalCrossLimit ?? Infinity)), label)
          const { box, floated, stacked, labelWidth } = metrics, { width, height } = box
          const area = { x: left, y: 0, width: contentWidth,
            height: Math.max(height, Number.isFinite(maximumObjectHeight) ? maximumObjectHeight : cursor + height) }
          const frame = { page: { ...area, content: area, pageNumber: 1 }, column: area, cursor, obstacles }
          const place = (wrap: readonly DocumentImageObstacle[]) => {
            const band = documentInlineNotePictureBand(left + indent, cursor, span, metrics, label, wrap)
            const available = band.width - labelWidth
            const shift = style.align === 'center' ? (available - width) / 2 : style.align === 'right' ? available - width : 0
            const position = floated ? positionDocumentImage(image, frame.page, area, cursor, box)
              : { x: band.x + shift + labelWidth, y: band.y + metrics.occupied - height }
            const marker = floated && label ? documentFloatingNoteLabel(image, { ...position, ...box }, left + indent, cursor, span, label, wrap) : undefined
            return { band, position, marker, occupied: marker?.height ?? band.height }
          }
          const { band, position, marker, occupied } = label ? placeBeforeNoteFloats(blocks, index, display, frame,
            style.spaceAfter, maximumObjectHeight, place, true, options.continuation?.complete) : place(obstacles)
          const positioned: LayoutImage = { blockId: paragraph.id, src: image.src, alt: image.alt, ...position, ...box, page: 0,
            objectImage: true, angle: image.angle, flipX: image.flipX, flipY: image.flipY, crop: image.crop, wrappingStyle: image.wrappingStyle ?? 'inline', layer: image.layer ?? 0,
            ...(options.tableCellId && fixedCellAnchor(image) ? { fixedCellAnchor: true as const } : {}),
            ...(options.tableCellId ? { tableCellId: options.tableCellId } : {}) }
          if (label) {
            if (marker) {
              output.dividers.push({ blockId: paragraph.id, noteLabelImageId: paragraph.id,
                ...(options.tableCellId ? { tableCellId: options.tableCellId } : {}), x: marker.x, y: marker.y,
                width: 0, height: label.height, page: 0, noteBodyLabel: label.place(0, 0, label.height) })
            } else positioned.noteBodyLabel = label.place(stacked ? band.x - position.x : -labelWidth, band.y - position.y, metrics.labelHeight)
            output.indivisible.push({ start: floated ? cursor + occupied - label.height : band.y, end: cursor + occupied, kind: 'line' })
          }
          output.images.push(positioned)
          const obstacle = documentImageObstacle(positioned, image)
          if (obstacle) obstacles.push(obstacle)
          if (inputAnchor) output.lines.push(layoutDocumentPictureInputAnchor(inputAnchor, positioned, target(inputAnchor.id), contentWidth, left, measurer, output.images, markers.get(inputAnchor.id), display))
          cursor += occupied
        }
      } else if (paragraph.type === DocBlockType.Divider) {
        const structuralLabel = markerFor(left, contentWidth)
        const area = { x: left, y: 0, width: contentWidth, height: Number.isFinite(maximumObjectHeight) ? maximumObjectHeight : cursor }
        const marker = structuralLabel && placeBeforeNoteFloats(blocks, index, display,
          { page: { ...area, content: area, pageNumber: 1 }, column: area, cursor, obstacles }, style.spaceAfter,
          maximumObjectHeight, wrap => {
            const band = documentNoteLabelBand(left, cursor, contentWidth, structuralLabel, wrap)
            return { ...band, occupied: documentDividerMetrics(paragraph, band.height).height }
          }, true, options.continuation?.complete)
        const labelHeight = marker?.height ?? 0
        const { border, bands, height } = documentDividerMetrics(paragraph, labelHeight)
        if (structuralLabel && marker) {
          output.dividers.push({ blockId: paragraph.id, ...(options.tableCellId ? { tableCellId: options.tableCellId } : {}),
            x: marker.x, y: marker.y, width: 0, height: structuralLabel.height,
            page: 0, noteBodyLabel: structuralLabel.place(0, 0, structuralLabel.height) })
          output.indivisible.push({ start: marker.y, end: cursor + height, kind: 'line' })
        }
        let extent = 0
        for (const [index, width] of bands.entries()) {
          if (index % 2 === 0) output.dividers.push({ blockId: paragraph.id, x: left, y: cursor + labelHeight + border.padding + extent + width / 2,
            ...(options.tableCellId ? { tableCellId: options.tableCellId } : {}),
            width: contentWidth, height: width, page: 0, color: border.color, style: border.style })
          extent += width
        }
        cursor += height
      } else if (!['pageBreak', 'columnBreak', 'sectionBreak'].includes(paragraph.type)) {
        const firstLine = output.lines.length
        if (!started) cursor += borderPlan?.leading ?? 0
        else if (resumed?.borderLeading !== undefined) cursor += assertSpace(resumed.borderLeading)
        const list = markers.get(paragraph.id), code = codeBlockData(paragraph)
        const floatingShapes: DocumentFloatingShape[] = []
        let sourceOffset = 0
        for (const run of paragraph.runs) {
          if (resumed && sourceOffset < resumed.offset) { sourceOffset += run.text.length; continue }
          const chart=documentChartGlyph(run,display,contentWidth,maximumImageHeight)
          if(chart&&chart.chart.placement.wrappingStyle!==DocWrapStyle.Inline&&(!chart.group||chart.group.primaryRef.kind===DocDrawingKind.Chart&&chart.group.primaryId===chart.chartId)){const area={x:left,y:0,width:contentWidth,height:Number.isFinite(maximumObjectHeight)?maximumObjectHeight:cursor+chart.box.height},rectangle={...positionDocumentImage(chart.chart.placement,{...area,content:area,pageNumber:1},area,cursor,chart.box),width:chart.box.width,height:chart.box.height},obstacle=documentImageObstacle(rectangle,chart.chart.placement)
            floatingShapes.push({shapeId:'chart:'+chart.chartId,rectangle,pageX:left,paragraphY:cursor});if(obstacle)obstacles.push(obstacle)}
          const shapeAtom = documentShapeGlyph(run, display, contentWidth, maximumImageHeight)
          if (shapeAtom && (shapeAtom.group?.placement??shapeAtom.shape.placement).wrappingStyle !== DocWrapStyle.Inline && (!shapeAtom.group||shapeAtom.group.primaryRef.kind===DocDrawingKind.Shape&&shapeAtom.group.primaryId===shapeAtom.shapeId)) {
            const area = { x: left, y: 0, width: contentWidth, height: Math.max(shapeAtom.box.height, Number.isFinite(maximumObjectHeight) ? maximumObjectHeight : cursor + shapeAtom.box.height) }
            const placed = positionDocumentFloatingShape(shapeAtom, { ...area, content: area, pageNumber: 1 }, area, cursor)
            floatingShapes.push(placed)
            if (placed.obstacle) obstacles.push(placed.obstacle)
          }
          const atom = documentImageAtom(run),imageGroup=atom&&display?.drawingGroups?.get('image:'+atom.imageId)
          if (atom && (imageGroup?.placement.wrappingStyle??atom.image.wrappingStyle ?? 'inline') !== 'inline' && (!imageGroup||imageGroup.primaryRef.kind===DocDrawingKind.Image&&imageGroup.primaryId===atom.imageId)) {
            const image = imageGroup?{...atom.image,...imageGroup.placement}:atom.image, box = documentImageGroupBox(image, contentWidth, maximumImageHeight,imageGroup)
            const area = { x: left, y: 0, width: contentWidth, height: Math.max(box.height, Number.isFinite(maximumObjectHeight) ? maximumObjectHeight : cursor + box.height) }
            const positioned: LayoutImage = { ...positionDocumentImage(image, { ...area, content: area, pageNumber: 1 }, area, cursor, box), ...box,
              blockId: atom.imageId, src: image.src, alt: image.alt, page: 0, objectImage: true,
              angle: image.angle, flipX: image.flipX, flipY: image.flipY, crop: image.crop, wrappingStyle: image.wrappingStyle, layer: image.layer ?? 0,
              ...(options.tableCellId && fixedCellAnchor(image) ? { fixedCellAnchor: true as const } : {}),
              ...(options.tableCellId ? { tableCellId: options.tableCellId } : {}),
              anchor: { target: target(paragraph.id), startOffset: sourceOffset, endOffset: sourceOffset + run.text.length } }
            if(!imageGroup)output.images.push(positioned)
            else floatingShapes.push({shapeId:'image:'+atom.imageId,rectangle:positioned,pageX:area.x,paragraphY:cursor})
            const obstacle = documentImageObstacle(positioned, image)
            if (obstacle) obstacles.push(obstacle)
          }
          sourceOffset += run.text.length
        }
        const nativeTable = parentCode !== undefined || options.tableCellId !== undefined
        const hasParagraphTabs = !code && !!documentParagraphTextTabs(paragraph, display)
        let available = contentWidth, measuredTabOffset = 0, measured = yield* measureDocumentParagraphSteps(paragraph, list, available, measurer, display, parentCode,
          resumed?.lineIndex ?? 0, resumed?.offset ?? 0, maximumImageHeight, nativeTable)
        let geometry = measured.geometry, rawLines = measured.lines, rawIndex = 0, lineIndex = resumed?.lineIndex ?? 0,
          baseOffset = resumed?.offset ?? 0, heightFloor = 0
        // A hidden final paragraph mark still owns a source position. It
        // contributes neither fixed line height nor paragraph spacing.
        const end = rawLines[0]
        if (atCellEnd && options.hideCellEndMark && paragraph.type === DocBlockType.Paragraph && !list && !code
          && !resumed && !floatingShapes.length && rawLines.length === 1 && end && !end.embedded
          && end.start === end.end && !end.glyphs.length && !paragraph.runs.some(run => run.text.length)
          && !borderPlan?.top && !borderPlan?.bottom && !borderPlan?.left && !borderPlan?.right) {
          cursor = paragraphStart
          const line = positionLine(end, target(paragraph.id), left + geometry.firstIndent, cursor,
            Math.max(1, contentWidth - geometry.firstIndent - geometry.rightIndent), 0, 0, paragraph.style.align, false)
          line.tableCellId = options.tableCellId
          line.baseline = cursor
          line.hiddenCellEndMark = true
          line.cellEndCaretExtent = measured.heights[0] ?? paragraphLineHeight(end.fontHeight, paragraph.style, display, nativeTable)
          output.lines.push(line)
          continue
        }
        if (rawLines[0]?.embedded) {
          // The embedded editor is one object in every host. Reusing its
          // measured height also prevents a table or story from reducing it
          // to the font height of its source label or splitting it into bands.
          const height = Math.min(measured.heights[0]!, options.verticalCrossLimit ?? Infinity)
          const band = documentImageWrapBands(
            { x: left, y: 0, width: contentWidth, height: 0 }, cursor, height, obstacles,
          ).sort((a, b) => b.width - a.width || a.x - b.x)[0]!
          cursor = band.y
          if (Math.abs(contentWidth - band.width) > 1e-6) measured = yield* measureDocumentParagraphSteps(
            paragraph, undefined, band.width, measurer, display, undefined, 0, 0, maximumImageHeight, nativeTable,
          )
          const line = positionLine(measured.lines[0]!, target(paragraph.id), band.x, cursor, band.width, height, 0, 'left', false)
          bindDocumentParagraphBorderFrame(line, left, contentWidth, measured.geometry)
          if (options.tableCellId) line.tableCellId = options.tableCellId
          output.lines.push(line)
          output.indivisible.push({ start: cursor, end: cursor + height, kind: 'line' })
          cursor += height
          rawIndex = rawLines.length
        }
        while (rawIndex < rawLines.length) {
          const raw = rawLines[rawIndex]!
          const wholeGeometry = paragraphGeometry(paragraph, list, contentWidth, measurer), wholeIndent = lineIndex === 0 ? wholeGeometry.firstIndent : wholeGeometry.indent
          const minimumHeight = paragraphLineHeight(Math.max(paragraph.runs[0]?.fontSize ? paragraph.runs[0].fontSize * 4 / 3 : 14.67,
            lineIndex === 0 ? wholeGeometry.markerHeight : 0), paragraph.style, display, nativeTable)
          const bands = documentImageWrapBands({ x: left + wholeIndent, y: 0,
            width: Math.max(1, contentWidth - wholeIndent - wholeGeometry.rightIndent), height: 0 }, cursor, Math.max(minimumHeight, heightFloor), obstacles)
          cursor = bands[0]!.y
          if (bands.length > 1) {
            const rowStart = baseOffset + raw.start, row = yield* measureDocumentImageTextRowSteps(paragraph, list, contentWidth, bands,
              measurer, display, parentCode, lineIndex, rowStart, maximumImageHeight, nativeTable, left)
            if (row.height > Math.max(minimumHeight, heightFloor) + 1e-6) { heightFloor = row.height; continue }
            const rowKey = `${paragraph.id}:relative:${cursor}:${rowStart}`
            for (const [fragmentIndex, fragment] of row.fragments.entries()) {
              const first = lineIndex === 0 && fragmentIndex === 0
              const line = positionLine(fragment.raw, target(paragraph.id), fragment.band.x, cursor, fragment.band.width, row.height,
                0, paragraph.style.align, !row.complete, first ? list?.marker ?? (paragraph.type === DocBlockType.Quote ? '│' : undefined) : undefined)
              Object.assign(line, { rowKey, fragmentIndex, fragmentCount: row.fragments.length })
              if (options.tableCellId) line.tableCellId = options.tableCellId
              if (first) appendListMarker(line, paragraph, list, wholeGeometry, fragment.band.x - wholeIndent, output.images)
              if (code) {
                line.codeBlock = { language: code.language, lineNumber: lineIndex + 1, numberVisible: fragmentIndex === 0 }
                line.x += 8; line.width = Math.max(1, line.width - 16); for (const glyph of line.glyphs) glyph.x += 8
                if (line.tabBars) line.tabBars = line.tabBars.map(position => position + 8)
              }
              if (first && paragraph.type === DocBlockType.Checklist) line.checklist = { blockId: paragraph.id, checked: paragraph.checklist?.checked === true }
              bindDocumentParagraphBorderFrame(line, left, contentWidth, wholeGeometry)
              bindDocumentFloatingShapeOrigins(line, floatingShapes)
              appendDocumentInlineImages(line, output.images); output.lines.push(line)
            }
            cursor += row.height; baseOffset = row.nextOffset; lineIndex++; rawIndex = 0; heightFloor = 0
            available = contentWidth; measuredTabOffset = 0
            measured = yield* measureDocumentParagraphSteps(paragraph, list, available, measurer, display, parentCode, lineIndex, baseOffset, maximumImageHeight, nativeTable)
            geometry = measured.geometry; rawLines = row.complete ? [] : measured.lines
            continue
          }
          const height = documentPhysicalLineHeight(rawLines, rawIndex, lineIndex, geometry.markerHeight, paragraph.style, display, nativeTable)
          heightFloor = Math.max(heightFloor, height)
          const actualBands = documentImageWrapBands({ x: left + wholeIndent, y: 0,
            width: Math.max(1, contentWidth - wholeIndent - wholeGeometry.rightIndent), height: 0 }, cursor, heightFloor, obstacles), band = actualBands[0]!
          cursor = band.y
          if (actualBands.length > 1) continue
          const measurementWidth = band.width + wholeIndent + wholeGeometry.rightIndent
          const tabOffset = hasParagraphTabs ? band.x - left - wholeIndent : 0
          if (Math.abs(available - measurementWidth) > 1e-6 || hasParagraphTabs && Math.abs(measuredTabOffset - tabOffset) > 1e-6) {
            // Rewrap only the unplaced suffix, retaining original UTF-16 offsets
            // for selection, note references, fields and nested-cell commands.
            baseOffset += raw.start; available = measurementWidth; measuredTabOffset = tabOffset
            measured = yield* measureDocumentParagraphSteps(paragraph, list, available, measurer, display, parentCode, lineIndex, baseOffset, maximumImageHeight, nativeTable, 0,
              hasParagraphTabs ? { offsetPx: tabOffset, widthPx: contentWidth } : undefined)
            geometry = measured.geometry; rawLines = measured.lines; rawIndex = 0
            continue
          }
          const line = positionLine({ ...raw, start: baseOffset + raw.start, end: baseOffset + raw.end,
            glyphs: raw.glyphs.map(glyph => ({ ...glyph, offset: baseOffset + glyph.offset, end: baseOffset + glyph.end })) },
          target(paragraph.id), band.x, cursor, geometry.width(lineIndex), height, 0, paragraph.style.align,
          rawIndex < rawLines.length - 1, lineIndex === 0 ? list?.marker ?? (paragraph.type === DocBlockType.Quote ? '│' : undefined) : undefined)
          if (options.tableCellId) line.tableCellId = options.tableCellId
          if (lineIndex === 0) appendListMarker(line, paragraph, list, geometry, band.x - wholeIndent, output.images)
          if (code) { line.codeBlock = { language: code.language, lineNumber: lineIndex + 1 }; line.x += 8; line.width = Math.max(1, line.width - 16); for (const glyph of line.glyphs) glyph.x += 8
            if (line.tabBars) line.tabBars = line.tabBars.map(position => position + 8) }
          if (lineIndex === 0 && paragraph.type === DocBlockType.Checklist) line.checklist = { blockId: paragraph.id, checked: paragraph.checklist?.checked === true }
          bindDocumentParagraphBorderFrame(line, left, contentWidth, wholeGeometry)
          bindDocumentFloatingShapeOrigins(line, floatingShapes)
          appendDocumentInlineImages(line, output.images)
          output.lines.push(line); cursor += height
          rawIndex++; lineIndex++; heightFloor = 0
        }
        if (borderPlan) {
          const lines = output.lines.slice(firstLine), first = lines.find(line => line.height > 0), last = lines.at(-1)
          if (first) first.paragraphBorderOpeningHeight = first.y - paragraphStart
          if (first && resumed?.borderLeading !== undefined) first.paragraphBorderContinuationOffset = resumed.borderLeading
          appendDocumentParagraphBorders(paragraph, borderPlan, lines, output.dividers, !!started && resumed?.borderTop !== true)
          if (first && !started && borderPlan.leading > 0) output.indivisible.push({ start: first.y - borderPlan.leading, end: first.y + first.height, kind: 'line' })
          if (last && borderPlan.tailRoom > 0) output.indivisible.push({ start: last.y, end: last.y + last.height + borderPlan.tailRoom, kind: 'line' })
          cursor += borderPlan.trailing
        }
        // The fixed SDK applies keepLines to nonfirst cell paragraphs only in
        // compatibility 15+. Cell keepNext/widow/pageBreakBefore do not enter
        // the document-only backtracking branches. Keep author flags intact.
        if (options.tableCellId && index > 0 && !resumed?.lineIndex
          && display?.paragraphBorderTraditional !== false && (display?.paragraphCompatibilityMode ?? 12) >= 15
          && (paragraph.style.keepLines ?? display?.paragraphKeepLinesDefault ?? false)) {
          const first = output.lines[firstLine]
          if (first) output.indivisible.push({ start: paragraphStart, end: cursor, kind: 'paragraph', firstLineEnd: first.y + first.height })
        }
      }
      const after = assertSpace(borderPlan?.spaceAfter ?? style.spaceAfter)
      if (atCellEnd && nesting === 0 && paragraph.type === DocBlockType.Paragraph && after > 0 && !borderPlan?.trailing) {
        const last = output.lines.at(-1)
        if (last?.target.cellBlockId === paragraph.id && Math.abs(last.y + last.height - cursor) <= 1e-6) {
          output.hasCellTrailingSpace = true
          if (output.lines.some(line => line.target.cellBlockId === paragraph.id
            && line.glyphs.some(glyph => glyph.width > 0 && glyph.text.trim().length > 0))) output.trailingParagraphSpace = after
        }
      }
      cursor += after
    }
  }
  for (const [index, blocks] of collections.entries()) yield* appendBlocks(output, blocks, 0, Math.max(1, options.width), 0, options.code, rootObstacles,
    options.tableCellId !== undefined && index === collections.length - 1)
  if (output.pageBreaks) output.pageBreaks = output.pageBreaks.filter(boundary => boundary.at < cursor - 1e-6)
  output.height = output.images.reduce((height, image) => image.objectImage ? Math.max(height, image.y + image.height) : height, cursor)
  return output
}
