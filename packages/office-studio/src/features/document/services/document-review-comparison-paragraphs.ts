import { DocRevisionKind } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'
import { documentId, runText } from '../model/document-model'
import { documentParagraphRevisionLayout, documentSupportsParagraphRevisions, paragraphRevisionBlockId,
  projectDocumentParagraphRevisions, supportedRevisionParagraph, type DocumentParagraphRevision, type DocumentParagraphRevisionRow } from '../model/document-paragraph-revisions'
import { documentRevisionInlineText, type DocumentRevisionState } from '../model/document-revisions'
import { assertDocumentPermission, permissionTargetsForBlock, type DocumentPermissionContext } from '../permissions/document-permissions'
import { comparisonRecord, documentComparisonParagraphProperties } from './document-review-comparison-properties'
import type { ComparisonParagraphPair } from './document-review-comparison-structure'
import type { ComparisonAuthor } from './document-review-comparison-text'

interface BodyRow { left?: DocumentBlock; right?: DocumentBlock }
const text = (block: DocumentBlock) => documentRevisionInlineText(runText(block.runs))
const ambiguous = () => new Error('无法唯一对齐整段修订：内容结构或待定修订发生冲突，未应用比较。')

/** ONLYOFFICE sdkjs word/sdk-all.js (99dbe255), A.prototype.createNode / hgj
 * and body comparison near dKe: match document nodes before applying changes
 * to their runs. Ordered equal anchors delimit gaps; paragraph text inside a
 * gap is paired in document order before remaining whole paragraphs are added
 * or removed. Inline diffing then retains each paired paragraph's real ID. */
export function alignDocumentBodyParagraphs(left: readonly DocumentBlock[], right: readonly DocumentBlock[]): BodyRow[] | undefined {
  const values = (blocks: readonly DocumentBlock[]) => {
    const result: Array<string | undefined> = []
    let units = 0
    for (const block of blocks) {
      if (!supportedRevisionParagraph(block)) { result.push(undefined); continue }
      const key = text(block)
      if ((units += key.length) > 120_000) throw new RangeError('文档正文超出比较预算。')
      result.push(key)
    }
    return result
  }
  const before = values(left), after = values(right)
  if (left.length === right.length && before.every((key, index) => key === after[index])) return undefined
  if (!left.every(supportedRevisionParagraph) || !right.every(supportedRevisionParagraph)) {
    if (left.length === right.length) return undefined
    throw ambiguous()
  }
  if ((left.length + 1) * (right.length + 1) > 800_000) throw new RangeError('段落对齐超出比较预算。')
  // A deterministic ordered LCS permits repeated/empty paragraphs and treats
  // moved text as insertions/deletions. Both decisions reconstruct an exact
  // branch; no semantic move identity is invented from repeated text.
  const columns = right.length + 1, lengths = new Uint16Array((left.length + 1) * columns)
  for (let a = left.length - 1; a >= 0; a--) for (let b = right.length - 1; b >= 0; b--) {
    lengths[a * columns + b] = before[a] === after[b] ? 1 + lengths[(a + 1) * columns + b + 1]!
      : Math.max(lengths[(a + 1) * columns + b]!, lengths[a * columns + b + 1]!)
  }
  const matches: Array<[number, number]> = []
  for (let a = 0, b = 0; a < left.length && b < right.length;) {
    if (before[a] === after[b]) { matches.push([a++, b++]); continue }
    if (lengths[(a + 1) * columns + b]! >= lengths[a * columns + b + 1]!) a++
    else b++
  }
  if (left.length === right.length && matches.every(([a, b]) => a === b)) return undefined
  const rows: BodyRow[] = []
  let l = 0, r = 0
  for (const [a, b] of matches) {
    if (a < l || b < r) throw ambiguous()
    while (l < a && r < b) rows.push({ left: left[l++]!, right: right[r++]! })
    while (l < a) rows.push({ left: left[l++]! })
    while (r < b) rows.push({ right: right[r++]! })
    rows.push({ left: left[l++]!, right: right[r++]! })
  }
  // Word marks the end of the changed paragraph and joins it to the next
  // paragraph when that mark goes away. The last mark has no such neighbour.
  while (l < left.length && r < right.length) rows.push({ left: left[l++]!, right: right[r++]! })
  if (l !== left.length || r !== right.length) throw new Error('正文末尾的整段修订没有可靠的后继段落，未应用比较。')
  return rows
}

function copyParagraph(block: DocumentBlock): DocumentBlock {
  const { sourceRefs: _refs, html: _html, source, ...metadata } = block.metadata
  const { inlines: _inlines, ...details } = comparisonRecord(comparisonRecord(source).details)
  const runs = block.runs.map(run => {
    const raw = comparisonRecord(run.metadata?.source)
    const { source: _source, ...meta } = run.metadata ?? {}
    return { ...run, id: documentId('run'), metadata: { ...meta, ...(raw.sourceFormat ? { source: { sourceFormat: raw.sourceFormat } } : {}) } }
  })
  return cloneModel({ ...block, id: documentId('paragraph'), runs,
    metadata: { ...metadata, ...(source ? { source: { details } } : {}) } })
}

export interface DocumentBodyComparisonPlan {
  pairs: ComparisonParagraphPair[]
  blocks: DocumentBlock[]
  paragraphs: DocumentParagraphRevision[]
}

export function assertDocumentParagraphComparisonPermission(model: DocumentModel, blockIds: Iterable<string>, context: DocumentPermissionContext): void {
  for (const id of new Set(blockIds)) {
    const targets = [{ scope: 'paragraph' as const, id }, ...permissionTargetsForBlock(model, id)]
    assertDocumentPermission(model.permissionRules ?? [], context, 'view', targets)
    assertDocumentPermission(model.permissionRules ?? [], context, 'edit', targets)
  }
}

function parsedBranch(model: DocumentModel, state: DocumentRevisionState, combine: boolean) {
  const pending = state.paragraphs ?? []
  const layout = documentParagraphRevisionLayout(model.blocks, pending)
  const owners = new Set(pending.map(paragraphRevisionBlockId))
  if (state.changes.some(change => owners.has(change.blockId))) throw ambiguous()
  const baseline = combine ? layout.filter(row => row.revision?.kind !== DocRevisionKind.Insertion).map(row => row.block) : model.blocks
  return { layout, baseline, pending }
}

export function planDocumentBodyParagraphComparison(original: DocumentModel, revised: DocumentModel, originalState: DocumentRevisionState,
  revisedState: DocumentRevisionState, combine: boolean, author: ComparisonAuthor, permission: DocumentPermissionContext): DocumentBodyComparisonPlan | undefined {
  const left = parsedBranch(original, originalState, combine), right = parsedBranch(revised, revisedState, combine)
  const aligned = alignDocumentBodyParagraphs(left.baseline, right.baseline)
  if (!aligned && !(combine && (left.pending.length || right.pending.length))) {
    // Compare resolves the original's pending paragraphs against the already
    // projected final body, even when there is no new structural change.
    return undefined
  }
  if (!documentSupportsParagraphRevisions(original) || !documentSupportsParagraphRevisions(revised)
    || !left.baseline.every(supportedRevisionParagraph) || !right.baseline.every(supportedRevisionParagraph)) throw ambiguous()
  if (aligned && combine && (left.pending.length || right.pending.length)) throw ambiguous()
  const rows = aligned ?? left.baseline.map((block, index) => ({ left: block, right: right.baseline[index]! }))
  const pairs: ComparisonParagraphPair[] = [], layout: DocumentParagraphRevisionRow[] = []
  const idSet = (blocks: readonly DocumentBlock[]) => new Set(blocks.map(block => block.id))
  if (idSet(left.baseline).size !== left.baseline.length || idSet(right.baseline).size !== right.baseline.length) throw ambiguous()
  const leftLineEdits = new Set(originalState.changes.map(change => change.blockId))
  const rightLineEdits = new Set(revisedState.changes.map(change => change.blockId))
  for (const row of rows) if (row.left && row.right) {
    if (!equivalentModelData(documentComparisonParagraphProperties(original, row.left), documentComparisonParagraphProperties(revised, row.right))) throw ambiguous()
    pairs.push({ block: row.left, revised: row.right, containingTables: [] })
  }
  const byRight = new Map(pairs.map(pair => [pair.revised.id, pair.block.id]))
  const oldDeletions = new Map<string, DocumentParagraphRevision>()
  const inserts = new Map<string, DocumentParagraphRevisionRow[]>()
  const requirePermission = new Set<string>()
  if (combine && !aligned) {
    const collect = (branch: typeof left, origin: boolean) => {
      const map = (id: string) => origin ? id : byRight.get(id)
      let next: string | undefined
      const own = new Map<string, DocumentParagraphRevisionRow[]>()
      for (const { block, revision } of [...branch.layout].reverse()) {
        if (!revision) { next = map(block.id); continue }
        if (!next) throw ambiguous()
        if (revision.kind === DocRevisionKind.Insertion) {
          const copy = origin ? block : copyParagraph(block)
          const group = own.get(next) ?? []
          group.push({ block: copy, revision: { ...revision, id: origin ? revision.id : documentId('revision'), blockId: copy.id } })
          own.set(next, group)
        } else {
          const id = map(block.id)
          if (!id || oldDeletions.has(id) || leftLineEdits.has(id)) throw ambiguous()
          oldDeletions.set(id, { ...revision, id: origin ? revision.id : documentId('revision') })
          requirePermission.add(id)
        }
      }
      for (const [anchor, members] of own) {
        if (inserts.has(anchor)) throw ambiguous()
        inserts.set(anchor, members.reverse()); requirePermission.add(anchor)
      }
    }
    collect(left, true); collect(right, false)
    // Insertions beside a removed paragraph could be placed on either side of
    // its mark after projection. Require an unaffected boundary for both edits.
    const nextOf = new Map(left.baseline.slice(0, -1).map((block, i) => [block.id, left.baseline[i + 1]!.id]))
    for (const id of oldDeletions.keys()) {
      const next = nextOf.get(id)
      if (!next || inserts.has(id) || inserts.has(next)) throw ambiguous()
      requirePermission.add(next)
    }
    if (pairs.some(pair => oldDeletions.has(pair.block.id) && rightLineEdits.has(pair.revised.id))) throw ambiguous()
  }
  let previous: DocumentBlock | undefined
  const gap: DocumentParagraphRevisionRow[] = []
  for (const row of rows) {
    if (row.left && row.right) {
      if (gap.length) {
        if (previous) requirePermission.add(previous.id)
        requirePermission.add(row.left.id)
        layout.push(...gap.splice(0))
      }
      layout.push(...(inserts.get(row.left.id) ?? []))
      const deletion = oldDeletions.get(row.left.id)
      layout.push({ block: row.left, revision: deletion?.kind === DocRevisionKind.Deletion ? { ...deletion, block: row.left } : undefined })
      previous = row.left
    } else if (row.left) {
      if (combine && leftLineEdits.has(row.left.id)) throw ambiguous()
      requirePermission.add(row.left.id)
      gap.push({ block: row.left, revision: { ...author, id: documentId('revision'), kind: 'deletion', block: row.left, beforeBlockId: '' } })
    } else if (row.right) {
      if (combine && rightLineEdits.has(row.right.id)) throw ambiguous()
      const block = copyParagraph(row.right)
      gap.push({ block, revision: { ...author, id: documentId('revision'), kind: 'insertion', blockId: block.id } })
    }
  }
  if (gap.length) throw ambiguous()
  assertDocumentParagraphComparisonPermission({ ...original, blocks: left.baseline }, requirePermission, permission)
  const projected = projectDocumentParagraphRevisions(layout, new Set(), 'accept')
  documentParagraphRevisionLayout(projected.blocks, projected.revisions)
  return { pairs, blocks: projected.blocks, paragraphs: projected.revisions }
}
