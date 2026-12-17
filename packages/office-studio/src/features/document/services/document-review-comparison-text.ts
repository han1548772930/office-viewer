import { DocRevisionKind } from '../../../domain/document-kinds'
import type { InlineRun } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'
import { documentId, runText } from '../model/document-model'
import { normalizeDocumentHighlight } from '../model/document-highlight'
import { comparisonRecord } from './document-review-comparison-properties'
import { documentRevisionInlineText, sortDocumentRevisions, type DocumentTrackedRevision } from '../model/document-revisions'
import { documentComparisonSpans, documentComparisonUtf16Range, type DocumentComparisonGranularity, type DocumentComparisonSpan } from './document-review-diff'

export type ComparisonAuthor = Pick<DocumentTrackedRevision, 'author' | 'authorId' | 'date'>
type Branch = 'original' | 'revised' | 'comparison'
export interface ReviewOperation {
  kind: 'insertion' | 'deletion'
  start: number
  end: number
  runs: InlineRun[]
  author: ComparisonAuthor
  branch: Branch
  id?: string
}

export class ComparisonText {
  readonly text: string
  private readonly entries: Array<{ start: number; end: number; run: InlineRun }> = []

  readonly runs: readonly InlineRun[]
  constructor(runs: readonly InlineRun[]) {
    this.runs = runs

    let offset = 0
    for (const run of runs) {
      const end = offset + run.text.length
      if (end !== offset) this.entries.push({ start: offset, end, run })
      offset = end
    }
    this.text = documentRevisionInlineText(runText(runs))
  }

  slice(start: number, end = this.text.length): InlineRun[] {
    if (start === end) return []
    let low = 0, high = this.entries.length
    while (low < high) {
      const mid = (low + high) >>> 1
      if (this.entries[mid]!.end <= start) low = mid + 1
      else high = mid
    }
    const result: InlineRun[] = []
    for (let i = low; i < this.entries.length; i++) {
      const entry = this.entries[i]!
      if (entry.start >= end) break
      result.push(start <= entry.start && end >= entry.end ? entry.run : { ...entry.run,
        text: entry.run.text.slice(Math.max(0, start - entry.start), end - entry.start) })
    }
    return result
  }
}

function sourceFormat(metadata: InlineRun['metadata']): unknown {
  const source = metadata?.source
  if (!source || typeof source !== 'object' || metadata?.officeStoryTextFormatCleared === true) return undefined
  const details = Reflect.get(source, 'details')
  return Reflect.get(source, 'sourceFormat') ?? (details && typeof details === 'object' ? Reflect.get(details, 'sourceFormat') : undefined)
}

function runStyle({ id: _id, text: _text, metadata, ...style }: InlineRun): Omit<InlineRun, 'id' | 'text'> {
  const format = sourceFormat(metadata), { documentProofing, officeFieldResultLanguage } = metadata ?? {}
  return { ...style, metadata: { documentProofing, officeFieldResultLanguage, ...(format ? { source: { sourceFormat: format } } : {}) } }
}

/** Reuse the shared styles only after package compatibility was checked. Copy
 * the property fragment and modeled marks, excluding the original run's raw
 * content, part ownership and anchor metadata. */
function transferRun(run: InlineRun): InlineRun {
  const style = runStyle(run), { officeTextStyleBaseline, officeStoryStyleBaseline } = run.metadata ?? {}
  // Materialize the effective tab without carrying a foreign style resolution
  // or unrelated source run identities into the destination document.
  const direct = comparisonRecord(run.metadata?.univerTextStyle)
  const resolution = comparisonRecord(run.metadata?.univerTextStyleResolution)
  const positionedTab = direct.positionedTab === undefined && resolution.version === 1
    ? comparisonRecord(resolution.inherited).positionedTab : direct.positionedTab
  return cloneModel({ ...style, id: documentId('run'), text: documentRevisionInlineText(run.text),
    metadata: { ...style.metadata, officeTextStyleBaseline, officeStoryStyleBaseline,
      ...(run.text.includes('\t') && positionedTab !== undefined ? { univerTextStyle: { positionedTab } } : {}) } })
}

const publicRunMarks = new Set(['ff', 'eastAsiaFontFamily', 'fs', 'cl', 'bg', 'bl', 'it', 'ul', 'st', 'va'])

function comparableRunStyle(run: InlineRun): unknown {
  const { metadata, ...style } = runStyle(run)
  const publicStyle = { ...comparisonRecord(comparisonRecord(run.metadata?.univerTextStyleResolution).inherited),
    ...comparisonRecord(run.metadata?.univerTextStyle) }
  const { s: _underline, t: underlineType, ...underline } = comparisonRecord(publicStyle.ul)
  const { s: _strike, ...strike } = comparisonRecord(publicStyle.st)
  const { rgb: _rgb, auto: _auto, ...color } = comparisonRecord(publicStyle.cl)
  const { rgb: _highlight, auto: _automaticHighlight, ...background } = comparisonRecord(publicStyle.bg)
  return { ...style, color: style.color.toUpperCase(), verticalAlign: style.verticalAlign ?? 'baseline',
    eastAsiaFontFamily: style.eastAsiaFontFamily ?? style.fontFamily, highlight: normalizeDocumentHighlight(style.highlight), metadata,
    publicStyle: Object.fromEntries(Object.entries(publicStyle).filter(([key]) => !publicRunMarks.has(key))),
    underlineType: style.underline && underlineType !== 12 ? underlineType : undefined, underline, strike, colorSource: color, background }
}

export function sameComparisonRuns(left: readonly InlineRun[], right: readonly InlineRun[]): boolean {
  const a = left.filter(run => run.text), b = right.filter(run => run.text)
  let i = 0, j = 0, x = 0, y = 0
  while (i < a.length && j < b.length) {
    const first = a[i]!, second = b[j]!, length = Math.min(first.text.length - x, second.text.length - y)
    const p = first.text.slice(x, x + length), q = second.text.slice(y, y + length)
    if ((p !== q && documentRevisionInlineText(p) !== documentRevisionInlineText(q))
      || !equivalentModelData(comparableRunStyle(first), comparableRunStyle(second))) return false
    x += length; y += length
    if (x === first.text.length) { i++; x = 0 }
    if (y === second.text.length) { j++; y = 0 }
  }
  return i === a.length && j === b.length
}

/** Convert existing tracked ranges to operations on their rejected text,
 * retaining both author and the precise rich text an insertion/deletion owns. */
export function projectComparisonBranch(visible: ComparisonText, revisions: DocumentTrackedRevision[], branch: Exclude<Branch, 'comparison'>):
  { base: ComparisonText; operations: ReviewOperation[] } {
  const parts: InlineRun[] = [], operations: ReviewOperation[] = []
  let offset = 0, baseOffset = 0
  for (const change of sortDocumentRevisions(revisions)) {
    const { startOffset, endOffset, author, authorId, date, id, kind } = change
    if (!documentComparisonUtf16Range(visible.text, startOffset, endOffset) || startOffset < offset
      || (kind === DocRevisionKind.Deletion ? startOffset !== endOffset : startOffset === endOffset)) throw new Error('文档含有重叠或失效的修订。')
    for (const part of visible.slice(offset, startOffset)) parts.push(part)
    baseOffset += startOffset - offset
    const runs = change.kind === DocRevisionKind.Deletion ? change.runs : visible.slice(startOffset, endOffset)
    const end = baseOffset + (kind === DocRevisionKind.Deletion ? runText(runs).length : 0)
    operations.push({ kind, start: baseOffset, end, runs, author: { author, authorId, date }, branch, ...(branch === 'original' ? { id } : {}) })
    if (kind === DocRevisionKind.Deletion) for (const run of runs) parts.push(run)
    offset = endOffset; baseOffset = end
  }
  for (const part of visible.slice(offset)) parts.push(part)
  return { base: new ComparisonText(parts), operations }
}

export function comparisonEqualSpans(before: ComparisonText, after: ComparisonText, spans: readonly DocumentComparisonSpan[]): DocumentComparisonSpan[] {
  const equal: DocumentComparisonSpan[] = []
  let a = 0, b = 0
  for (const span of [...spans, { beforeStart: before.text.length, afterStart: after.text.length, beforeEnd: before.text.length, afterEnd: after.text.length }]) {
    if (!sameComparisonRuns(before.slice(a, span.beforeStart), after.slice(b, span.afterStart))) throw new Error('正文含有无法用行内插入或删除表达的格式差异。')
    equal.push({ beforeStart: a, beforeEnd: span.beforeStart, afterStart: b, afterEnd: span.afterStart })
    a = span.beforeEnd; b = span.afterEnd
  }
  return equal
}

export function comparisonTextOperations(before: ComparisonText, after: ComparisonText, spans: readonly DocumentComparisonSpan[], author: ComparisonAuthor): ReviewOperation[] {
  const result: ReviewOperation[] = []
  for (const { beforeStart, beforeEnd, afterStart, afterEnd } of spans) {
    if (beforeStart < beforeEnd) result.push({ kind: 'deletion', start: beforeStart, end: beforeEnd,
      runs: before.slice(beforeStart, beforeEnd), branch: 'comparison', author })
    if (afterStart < afterEnd) result.push({ kind: 'insertion', start: beforeEnd, end: beforeEnd,
      runs: after.slice(afterStart, afterEnd), branch: 'comparison', author })
  }
  return result
}

const mergeConflict = () => new Error('两份文档的修订重叠或无法定位到共同文本，未合并任何更改。')

/** A revision from the second source can cross only text that aligned to the
 * same unchanged interval in the destination. Ambiguous boundaries abort. */
export function mapRevisedOperations(operations: readonly ReviewOperation[], equal: readonly DocumentComparisonSpan[], original: ComparisonText): ReviewOperation[] {
  let first = 0
  return operations.map(operation => {
    while (first < equal.length && equal[first]!.afterEnd < operation.start) first++
    let mapped: number | undefined
    for (let i = first; i < equal.length && equal[i]!.afterStart <= operation.start; i++) {
      const span = equal[i]!
      if (span.afterEnd < operation.end) continue
      const start = span.beforeStart + operation.start - span.afterStart
      if (mapped !== undefined && start !== mapped) throw mergeConflict()
      mapped = start
    }
    if (mapped === undefined) throw mergeConflict()
    const end = mapped + operation.end - operation.start
    const runs = operation.kind === DocRevisionKind.Deletion ? original.slice(mapped, end) : operation.runs
    return { ...operation, start: mapped, end, runs }
  })
}

function uniqueBranchOperations(group: readonly ReviewOperation[]): readonly ReviewOperation[] {
  const branches = new Map<Branch, ReviewOperation[]>()
  for (const operation of group) {
    const entries = branches.get(operation.branch) ?? []
    entries.push(operation); branches.set(operation.branch, entries)
  }
  const preferred = branches.get('original') ?? branches.values().next().value ?? []
  for (const operations of branches.values()) if (operations.length !== preferred.length || operations.some((operation, i) => {
    const other = preferred[i]!
    return operation.end !== other.end || !equivalentModelData(operation.author, other.author) || !sameComparisonRuns(operation.runs, other.runs)
  })) throw mergeConflict()
  return preferred
}

/** Apply branch operations once to the base. A deletion at a given output
 * offset precedes an insertion at that offset in the native writer. Adjacent
 * deletions retain source order so rejecting them restores the original. */
export function materializeComparison(base: ComparisonText, source: ReviewOperation[], blockId: string): { runs: InlineRun[]; changes: DocumentTrackedRevision[] } {
  const operations = source.sort((a, b) => a.start - b.start || Number(a.kind === DocRevisionKind.Deletion) - Number(b.kind === DocRevisionKind.Deletion))
  const runs: InlineRun[] = [], changes: DocumentTrackedRevision[] = []
  let cursor = 0, units = 0
  const append = (parts: readonly InlineRun[]) => { for (const run of parts) { runs.push(run); units += run.text.length } }
  for (let i = 0; i < operations.length;) {
    const { start, kind } = operations[i]!
    let end = i + 1
    while (operations[end]?.start === start && operations[end]?.kind === kind) end++
    if (start < cursor) throw mergeConflict()
    append(base.slice(cursor, start)); cursor = start
    const group = uniqueBranchOperations(operations.slice(i, end))
    for (const operation of group) {
      const anchor = { ...operation.author, id: operation.id ?? documentId('revision'), blockId, startOffset: units }
      if (operation.kind === DocRevisionKind.Insertion) {
        append(operation.branch === 'original' ? operation.runs : operation.runs.map(transferRun))
        changes.push({ ...anchor, kind: 'insertion', endOffset: units })
      } else {
        if (operation.start !== cursor) throw mergeConflict()
        cursor = operation.end
        changes.push({ ...anchor, kind: 'deletion', endOffset: units, runs: operation.runs })
      }
    }
    i = end
  }
  append(base.slice(cursor))
  const seen = new Set<string>()
  return { runs: runs.map(run => {
    if (seen.has(run.id)) return { ...run, id: documentId('run') }
    seen.add(run.id); return run
  }), changes: sortDocumentRevisions(changes) }
}

/** One text interval between structural anchors uses exactly the same diff,
 * branch projection and conflict rules as an ordinary whole paragraph. */
export function compareDocumentComparisonRuns(beforeRuns: readonly InlineRun[], afterRuns: readonly InlineRun[],
  oldChanges: DocumentTrackedRevision[], sourceChanges: DocumentTrackedRevision[], blockId: string,
  options: { combine: boolean; granularity: DocumentComparisonGranularity; author: ComparisonAuthor;
    spendCells(count: number): void; spendOperations(count: number): void }): { runs: InlineRun[]; changes: DocumentTrackedRevision[] } {
  const oldVisible = new ComparisonText(beforeRuns), revisedVisible = new ComparisonText(afterRuns)
  const original = options.combine || oldChanges.length ? projectComparisonBranch(oldVisible, oldChanges, 'original') : undefined
  const source = options.combine || sourceChanges.length ? projectComparisonBranch(revisedVisible, sourceChanges, 'revised') : undefined
  const before = options.combine ? original!.base : oldVisible, after = options.combine ? source!.base : revisedVisible
  const spans = documentComparisonSpans(before.text, after.text, options.granularity, options.spendCells)
  const equal = comparisonEqualSpans(before, after, spans)
  const operations = comparisonTextOperations(before, after, spans, options.author)
  if (options.combine) {
    for (const operation of original!.operations) operations.push(operation)
    for (const operation of mapRevisedOperations(source!.operations, equal, before)) operations.push(operation)
  }
  options.spendOperations(operations.length)
  return materializeComparison(before, operations, blockId)
}
