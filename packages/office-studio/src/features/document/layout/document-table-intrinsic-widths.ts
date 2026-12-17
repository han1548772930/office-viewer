import { DocBlockType } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentCodeConfig } from '../../../domain/model'
import { documentTableCellBlocks } from '../model/document-table-continuations'
import { imageForBlock, tableForBlock, type DocumentRun } from '../model/document-model'
import { codeBlockData } from '../code-blocks/code-blocks'
import { documentStructuredChildContainers, isDocumentStructuredBlock } from '../model/document-structural-blocks'
import { documentTableGrid, type DocumentTableGrid } from '../model/document-table-grid'
import { documentTableProjectedColumns, documentTableGridInsets, documentTableRowBoxes, documentTableCellBox } from './document-table-spacing'
import { documentTableHasWidth, documentTablePreferredWidth, documentTableStartIndent } from '../model/document-table-style'
import type { ParagraphListMarker } from '../model/document-lists'
import { completeDocumentLayout, type DocumentPaginationProgress, type DocumentTextLayoutDisplay, type LayoutMeasurer } from './document-layout-types'
import { measureDocumentParagraphLines, paragraphGeometry } from './document-paragraph-layout'
import { documentGlyphJoinsWord, wrapRuns, type RawGlyph } from './document-text-layout'
import { documentLineBreakForbidden } from './document-line-breaking'
import { documentDecoratedBlockInsets, documentColumnMetrics } from './document-structural-layout'
import { documentParagraphDirection } from './document-bidi-line'

export interface DocumentTableIntrinsicWidth { minimum: number; preferred: number }

/** Keep the paragraph kernel's unbreakable word boundaries while omitting
 * whitespace that would hang beyond the last visible piece. */
function nativeLineWidth(glyphs: readonly RawGlyph[], first: number, indent: number, joinWords: boolean): DocumentTableIntrinsicWidth {
  let piece = 0, advance = 0, visible = 0, minimum = Math.max(0, first)
  let pieceIndent = first
  for (const [index, glyph] of glyphs.entries()) {
    const previous = glyphs[index - 1]
    if (previous && !(joinWords && documentGlyphJoinsWord(previous) && documentGlyphJoinsWord(glyph))
      && !documentLineBreakForbidden(previous.text, glyph.text)) {
      piece = 0
      pieceIndent = indent
    }
    piece += glyph.width
    advance += glyph.width
    if (glyph.text.trim().length) {
      minimum = Math.max(minimum, pieceIndent + piece)
      visible = advance
    }
  }
  return { minimum, preferred: Math.max(minimum, first + visible) }
}

function supportsNativeAutoFit(grid: DocumentTableGrid, markers: Map<string, ParagraphListMarker>): boolean {
  if (documentTableHasWidth(grid.table) && !grid.anchors.some(({ cell }) => cell.style.preferredWidth != null)) return false
  if (grid.table.rows.some(row => row.style?.gridBefore || row.style?.gridAfter)) return false
  return grid.anchors.every(({ cell, colSpan, rowSpan }) => rowSpan === 1 && colSpan === 1
    && (!cell.style.textDirection || cell.style.textDirection === 'lrTb')
    && documentTableCellBlocks(cell).every(child => child.type === DocBlockType.Paragraph && !markers.has(child.id) && !codeBlockData(child)))
}

function nativeFit(grid: DocumentTableGrid, fixed: number[], columns: DocumentTableIntrinsicWidth[], available: number): number[] {
  const sum = (values: number[]) => values.reduce((total, width) => total + width, 0)
  const ceilTwip = (width: number) => Math.ceil(width * 15 - 1e-8) / 15
  const reference = sum(fixed), requests = fixed.map(() => 0)
  for (const { column, cell } of grid.anchors) {
    const request = documentTablePreferredWidth(cell.style.preferredWidth, reference)
    if (request != null) requests[column] = Math.max(requests[column]!, request)
  }
  const minimums = columns.map(column => ceilTwip(column.minimum)), minimum = sum(minimums)
  const widths = columns.map((column, index) => Math.max(minimums[index]!, requests[index] || column.preferred))
  const desired = sum(widths)
  if (!(desired > 0) || !Number.isFinite(desired)) return fixed
  const target = documentTableHasWidth(grid.table) ? Math.max(reference, minimum) : ceilTwip(Math.max(minimum, Math.min(available, desired)))
  let weights: number[]
  if (target < desired) weights = widths.map((width, index) => Math.max(0, width - minimums[index]!))
  else {
    weights = columns.map((column, index) => requests[index] ? 0 : Math.max(0, column.preferred - minimums[index]!))
    if (!sum(weights)) weights = widths.map((width, index) => requests[index] ? 0 : Math.max(1, width))
    if (!sum(weights)) weights = widths
  }
  const scale = (target - desired) / (sum(weights) || 1)
  let remaining = target
  const resolved = widths.map((width, index) => {
    const result = index === widths.length - 1 ? remaining : Math.round((width + weights[index]! * scale) * 15) / 15
    remaining -= result
    return result
  })
  return resolved.some(width => width <= 0 || !Number.isFinite(width)) || resolved.every((width, index) => Math.abs(width - fixed[index]!) < 0.01)
    ? fixed : resolved
}

/** Uses the same glyph/inline-object metrics as paragraph layout; no model width is rewritten. */
function paragraphWidth(block: DocumentBlock, markers: Map<string, ParagraphListMarker>, measurer: LayoutMeasurer, display?: DocumentTextLayoutDisplay, code?: DocumentCodeConfig, native = false): DocumentTableIntrinsicWidth {
  const nested = tableForBlock(block)
  if (nested) {
    const columns = intrinsicDocumentTableColumns(block, markers, measurer, display, code)
    const frame = documentTableGridInsets(documentTableRowBoxes(documentTableGrid(nested), false))
    const offset = Math.max(0, documentTableStartIndent(nested)) + frame.left + frame.right
    if (nested.style?.layout !== 'auto' && nested.columnWidths?.length) {
      const fixed = nested.style?.preferredWidth?.type === 'dxa' && nested.style.preferredWidth.value > 0
        ? nested.style.preferredWidth.value / 15 + Math.max(0, documentTableStartIndent(nested))
        : nested.columnWidths.reduce((sum, width) => sum + width, 0) + offset
      return { minimum: fixed, preferred: fixed }
    }
    return { minimum: columns.reduce((sum, column) => sum + column.minimum, offset),
      preferred: Math.max(nested.style?.width ?? 0, columns.reduce((sum, column) => sum + column.preferred, offset)) }
  }
  if (isDocumentStructuredBlock(block)) {
    const groups = documentStructuredChildContainers(block).map(blocks => blocks.map(child => paragraphWidth(child, markers, measurer, display, block.code ?? code)))
    const widths = groups.map(items => ({ minimum: Math.max(1, ...items.map(item => item.minimum)), preferred: Math.max(1, ...items.map(item => item.preferred)) }))
    if (block.type === DocBlockType.Columns) {
      const metrics = documentColumnMetrics(block.columns!), gap = block.columns!.gap * Math.max(0, widths.length - 1)
      return { minimum: widths.reduce((sum, item) => sum + item.minimum + 2 * metrics.horizontalPadding, gap),
        preferred: widths.reduce((sum, item) => sum + item.preferred + 2 * metrics.horizontalPadding, gap) }
    }
    const inset = documentDecoratedBlockInsets(block), padding = inset.left + inset.right
    return { minimum: Math.max(1, ...widths.map(item => item.minimum)) + padding, preferred: Math.max(1, ...widths.map(item => item.preferred)) + padding }
  }
  const image = imageForBlock(block)
  if (image) { const width = Math.max(1, image.width || 320); return { minimum: width, preferred: width } }
  if (['divider', 'pageBreak', 'columnBreak', 'sectionBreak'].includes(block.type)) return { minimum: 1, preferred: 1 }
  const legacy = codeBlockData(block), effectiveCode = code ?? (legacy ? { language: legacy.language, showLineNumbers: legacy.lineNumbers,
    tabSize: legacy.tabSize ?? 4, wrap: legacy.wrap ?? true } : undefined)
  const { geometry, lines } = effectiveCode ? measureDocumentParagraphLines(block, markers.get(block.id), Number.MAX_SAFE_INTEGER, measurer, display, { ...effectiveCode, wrap: false })
    : { geometry: paragraphGeometry(block, markers.get(block.id), 1_000_000, measurer),
      lines: wrapRuns(block.runs as DocumentRun[], Number.POSITIVE_INFINITY, measurer, block.style.wordWrap === true, undefined, undefined,
        { ...display, leading: display?.leadingLabels?.get(block.id), bodyLabels: display?.positionedNoteLabels?.get(block.id) }, { direction: documentParagraphDirection(block) }) }
  let minimum = 1, preferred = 1
  for (const [index, line] of lines.entries()) {
    if (native) {
      const traditional = display?.paragraphBorderTraditional === true
      const indent = traditional ? geometry.indent + geometry.rightIndent : 0
      const first = traditional && index === 0 ? geometry.firstIndent + geometry.rightIndent : indent
      const metrics = nativeLineWidth(line.glyphs, first, indent, block.style.wordWrap !== true)
      minimum = Math.max(minimum, metrics.minimum)
      preferred = Math.max(preferred, metrics.preferred)
      continue
    }
    const indent = Math.max(0, index === 0 ? geometry.firstIndent : geometry.indent) + Math.max(0, geometry.rightIndent)
    preferred = Math.max(preferred, line.width + indent)
    // The paragraph kernel can break a long word at grapheme boundaries.
    // A formula/image glyph remains indivisible, matching that same fallback.
    for (const glyph of line.glyphs) minimum = Math.max(minimum, glyph.width + indent)
  }
  return { minimum: effectiveCode?.wrap === false ? Math.max(minimum, preferred) : minimum, preferred: Math.max(minimum, preferred) }
}

function* intrinsicDocumentTableColumnSteps(block: DocumentBlock, markers: Map<string, ParagraphListMarker>, measurer: LayoutMeasurer, display?: DocumentTextLayoutDisplay, code?: DocumentCodeConfig, native = false): Generator<DocumentPaginationProgress, DocumentTableIntrinsicWidth[]> {
  const table = tableForBlock(block)
  if (!table) throw new RangeError('表格模型不存在')
  const grid = documentTableGrid(table), columns = Array.from({ length: grid.columnCount }, () => ({ minimum: 1, preferred: 1 }))
  const constraints: Array<DocumentTableIntrinsicWidth & { owner: (typeof grid.anchors)[number] }> = []
  const total = grid.anchors.length, tracked = total >= 32
  if (tracked) yield { phase: 'table-widths', completed: 0, total }
  for (const owner of grid.anchors) {
    const { margin } = documentTableCellBox(grid, owner)
    let minimum = 1, preferred = 1
    for (const child of documentTableCellBlocks(owner.cell)) {
      const width = paragraphWidth(child, markers, measurer, display, code, native)
      minimum = Math.max(minimum, width.minimum); preferred = Math.max(preferred, width.preferred)
    }
    constraints.push({ owner, minimum: minimum + margin.left + margin.right, preferred: preferred + margin.left + margin.right })
    if (tracked) yield { phase: 'table-widths', completed: constraints.length, total }
  }
  constraints.sort((left, right) => left.owner.colSpan - right.owner.colSpan)
  for (const constraint of constraints) {
    const start = constraint.owner.column, end = start + constraint.owner.colSpan
    for (const field of ['minimum', 'preferred'] as const) {
      let current = 0
      for (let column = start; column < end; column++) current += columns[column]![field]
      const extra = Math.max(0, constraint[field] - current) / constraint.owner.colSpan
      for (let column = start; column < end; column++) columns[column]![field] += extra
    }
    for (let column = start; column < end; column++) columns[column]!.preferred = Math.max(columns[column]!.minimum, columns[column]!.preferred)
  }
  return columns
}

export function intrinsicDocumentTableColumns(block: DocumentBlock, markers: Map<string, ParagraphListMarker>, measurer: LayoutMeasurer, display?: DocumentTextLayoutDisplay, code?: DocumentCodeConfig): DocumentTableIntrinsicWidth[] {
  return completeDocumentLayout(intrinsicDocumentTableColumnSteps(block, markers, measurer, display, code))
}

/** Auto layout honors content and colSpan constraints within the requested/page width. */
export function measureDocumentTableColumnWidths(block: DocumentBlock, available: number, markers: Map<string, ParagraphListMarker>, measurer: LayoutMeasurer, display?: DocumentTextLayoutDisplay, code?: DocumentCodeConfig): number[] {
  return completeDocumentLayout(measureDocumentTableColumnSteps(block, available, markers, measurer, display, code))
}

export function* measureDocumentTableColumnSteps(block: DocumentBlock, available: number, markers: Map<string, ParagraphListMarker>, measurer: LayoutMeasurer, display?: DocumentTextLayoutDisplay, code?: DocumentCodeConfig): Generator<DocumentPaginationProgress, number[]> {
  const table = tableForBlock(block)
  if (!table) throw new RangeError('表格模型不存在')
  const grid = documentTableGrid(table), fixed = documentTableProjectedColumns(grid, available)
  if (table.style?.layout !== 'auto') return fixed
  const native = table.style.preferredWidth != null || !!table.style.nativeGridTwips || grid.anchors.some(({ cell }) => !!cell.style.preferredWidth)
  if (native && (code || !supportsNativeAutoFit(grid, markers))) return fixed
  const columns = yield* intrinsicDocumentTableColumnSteps(block, markers, measurer, display, code, native)
  if (native) return nativeFit(grid, fixed, columns, available)
  const minimum = columns.reduce((sum, column) => sum + column.minimum, 0), preferred = columns.reduce((sum, column) => sum + column.preferred, 0)
  const requested = table.style.width ?? preferred
  if (!Number.isFinite(requested) || requested <= 0) throw new RangeError('表格宽度必须大于零')
  const indent = table.style.positioning ? 0 : Math.max(0, documentTableStartIndent(table))
  const target = Math.max(minimum, Math.min(requested, Math.max(1, available - indent)))
  if (target <= preferred) {
    const room = preferred - minimum, fraction = room > 0 ? (target - minimum) / room : 0
    return columns.map(column => column.minimum + (column.preferred - column.minimum) * fraction)
  }
  const totalWeight = fixed.reduce((sum, width) => sum + width, 0)
  return columns.map((column, index) => column.preferred + (target - preferred) * fixed[index]! / totalWeight)
}
