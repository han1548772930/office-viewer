import { DocBlockType, DocNoteKind, DocRevisionKind } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { OFFICE_EMBEDDED_DOC_BLOCK } from '../../../domain/office-embedded-anchor'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'
import { documentBookmarkMetadata } from './document-bookmark-anchors'
import { documentBlockHostId, documentEditingBlockHost, documentStoredBlockHosts, sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from './document-block-host'
import { blockAtPoint, runText, textTargets } from './document-model'
import type { DocumentTrackedRevision } from './document-revisions'
import { isDocumentTextBoundary } from './document-story'
import { documentNoteReferenceRunMatches } from './document-note-reference'

interface ParagraphRevisionAuthor { id: string; author: string; authorId?: string; sourceAuthorId?: string; date?: string }
export type DocumentParagraphRevision = ParagraphRevisionAuthor & (
  | { kind: 'insertion'; blockId: string }
  | { kind: 'deletion'; block: DocumentBlock; beforeBlockId: string; children?: DocumentTrackedRevision[] }
)
export type DocumentDeletedParagraphRevision = Extract<DocumentParagraphRevision, { kind: 'deletion' }>
export interface DocumentParagraphRevisionRow { block: DocumentBlock; revision?: DocumentParagraphRevision }

/** The unchanged successor can retain inline note references. A table or a
 * synthetic block does not provide the paragraph mark owned by this model. */
export function supportedRevisionParagraphSuccessor(block: DocumentBlock | undefined): boolean {
  if (!block) return false
  return (block.type === DocBlockType.Paragraph || block.type === DocBlockType.Heading) && !block.children?.length && !block.columns && !block.list
    && !block.checklist && !block.sectionBreak && !block.metadata.documentTextFields && !block.metadata.nativeFieldSource && !block.metadata.nativeComplexInlineBreak
    && !block.metadata[OFFICE_EMBEDDED_DOC_BLOCK] && !block.metadata.codeBlock && !block.metadata.officeNoteBodyMarkers
}

export function supportedRevisionParagraph(block: DocumentBlock): boolean {
  return supportedRevisionParagraphSuccessor(block) && supportedParagraphRuns(block.runs)
}

function supportedParagraphRuns(runs: DocumentBlock['runs']): boolean {
  return runs.every(run => !/[\uFFFC\r\u2029]/u.test(run.text) && !run.href && !run.metadata?.link
      && !run.metadata?.note && !run.metadata?.noteReference && !run.metadata?.footnoteId && !run.metadata?.endnoteId
      && !run.metadata?.noteBodyMarker && !run.metadata?.shapeAtom && !run.metadata?.chartAtom && !run.metadata?.imageAtom
      && !run.metadata?.latexFormula && !run.metadata?.univerBodyHyperlinkSource
      && !run.metadata?.univerBodyCustomBlock && !run.metadata?.univerBodyDrawingSource)
}

/** Offsets belong to the retained paragraph as it stood before its deletion. */
export function validateDeletedParagraphRevisionChildren(revision: DocumentDeletedParagraphRevision): void {
  if (revision.children === undefined) return
  if (!Array.isArray(revision.children) || !supportedRevisionParagraph(revision.block)) throw new TypeError('归档段落修订无效。')
  validateArchivedTextRanges(revision)
}

/** The caller validates the host. An independent text insertion may border,
 * but never absorb, an inline object retained by a table archive. */
export function validateArchivedTextRanges(revision: DocumentDeletedParagraphRevision): void {
  if (revision.children === undefined) return
  if (!Array.isArray(revision.children)) throw new TypeError('归档文字修订无效。')
  const text = runText(revision.block.runs)
  let end = 0
  for (const change of revision.children) {
    if (!change?.id || change.id === revision.id || change.blockId !== revision.block.id
      || !isDocumentTextBoundary(text, change.startOffset) || !isDocumentTextBoundary(text, change.endOffset)
      || change.startOffset < end || change.startOffset > change.endOffset
      || [change.startNoteReferenceCount, change.endNoteReferenceCount, change.startBodyMarkerCount, change.endBodyMarkerCount]
        .some(count => count !== undefined && count !== 0)
      || (change.kind === DocRevisionKind.Insertion ? change.startOffset === change.endOffset || change.runs !== undefined
          || text.slice(change.startOffset, change.endOffset).includes('\uFFFC')
        : change.kind !== DocRevisionKind.Deletion || change.startOffset !== change.endOffset || !Array.isArray(change.runs)
          || !supportedParagraphRuns(change.runs) || !runText(change.runs))) {
      throw new TypeError('归档段落的独立文字修订无效。')
    }
    end = change.endOffset
  }
}

const record = (value: unknown) => value && typeof value === 'object' ? value as Record<string, unknown> : {}
const nonempty = (value: unknown) => Array.isArray(value) && value.length > 0

/** Independent stories and notes do not belong to the revised paragraph.
 * Range and drawing relationships still need an explicit structural rebase. */
export function documentSupportsParagraphRevisions(model: DocumentModel): boolean {
  const retained = record(record(model.metadata?.univerBodySource).body)
  // Public note atoms are already owned by their live runs and regenerated
  // on save. Only unmodelled ranges require the structural rebase guard.
  const unknownRanges = Array.isArray(retained.customRanges) && retained.customRanges.some(value => {
    const range = record(value), id = record(range.properties).noteId
    const kind = range.rangeType === 8 ? 'footnote' : range.rangeType === 9 ? 'endnote' : undefined
    const note = kind && typeof id === 'string' ? model[kind === DocNoteKind.Footnote ? 'footnotes' : 'endnotes']?.[id] : undefined
    return !note || typeof range.rangeId !== 'string' || !textTargets(model).some(target =>
      blockAtPoint(model, target)?.runs.some(run => record(run.metadata?.univerBodyNoteRangeSource).rangeId === range.rangeId
        && documentNoteReferenceRunMatches(run, note, kind)))
  })
  return !(model.contentControls?.length || model.customXmlParts?.length || model.shapes?.length || model.charts?.length || model.watermark
    || Object.keys(model.comments ?? {}).length || documentBookmarkMetadata(model.metadata).length
    || nonempty(record(model.metadata?.nativeBookmarkSource).unmapped) || nonempty(record(model.metadata?.nativeStoryOwnerSource).unmapped)
    || nonempty(record(model.metadata?.nativeContentControlSource).unmapped) || nonempty(model.metadata?.nativeDocumentDrawings)
    || model.metadata?.documentMailMergeConnection || nonempty(model.metadata?.documentTextFields)
    || unknownRanges || [retained.customDecorations, retained.docxRawBlocks].some(nonempty))
}

export function paragraphRevisionBlockId(change: DocumentParagraphRevision): string {
  return change.kind === DocRevisionKind.Insertion ? change.blockId : change.block.id
}

export function documentParagraphRevisionGroups(model: DocumentModel, revisions: readonly DocumentParagraphRevision[]) {
  const groups: Array<{ host?: DocumentAuxiliaryBlockHost; blocks: DocumentBlock[]; revisions: DocumentParagraphRevision[] }> = [
    { host: documentEditingBlockHost(model), blocks: model.blocks, revisions: [] },
    ...documentStoredBlockHosts(model).filter(entry => !sameDocumentBlockHost(entry.host, documentEditingBlockHost(model)))
      .map(entry => ({ ...entry, revisions: [] as DocumentParagraphRevision[] })),
  ]
  const owners = new Map<string, typeof groups[number]>()
  for (const group of groups) for (const block of group.blocks) {
    if (owners.has(block.id)) throw new Error('整段修订的内容区标识重复。')
    owners.set(block.id, group)
  }
  for (const revision of revisions) {
    const owner = owners.get(revision.kind === DocRevisionKind.Insertion ? revision.blockId : revision.beforeBlockId)
    if (!owner) throw new Error('整段修订的实际内容区已失效。')
    owner.revisions.push(revision)
  }
  return groups.filter(group => group.revisions.length)
}

/** Markup order is the live body plus complete deleted paragraphs before their
 * next live paragraph. An insertion owns the actual live paragraph and mark. */
export function documentParagraphRevisionLayout(blocks: readonly DocumentBlock[], revisions: readonly DocumentParagraphRevision[]): DocumentParagraphRevisionRow[] {
  if (!revisions.length) return blocks.map(block => ({ block }))
  const live = new Map(blocks.map(block => [block.id, block])), inserted = new Map<string, DocumentParagraphRevision>()
  const deleted = new Map<string, DocumentParagraphRevisionRow[]>(), ids = new Set<string>(), owners = new Set<string>()
  if (!blocks.length || live.size !== blocks.length) throw new Error('段落修订的正文标识无效。')
  for (const revision of revisions) {
    const id = paragraphRevisionBlockId(revision)
    if (!revision.id || ids.has(revision.id) || !id || owners.has(id)) throw new Error('段落修订的标识重复或无效。')
    ids.add(revision.id); owners.add(id)
    if (revision.kind === DocRevisionKind.Insertion) {
      const block = live.get(id)
      if (!block || !supportedRevisionParagraph(block)) throw new Error('插入修订的正文段落已失效。')
      inserted.set(id, revision)
    } else {
      if (live.has(id) || !supportedRevisionParagraph(revision.block) || !live.has(revision.beforeBlockId)) throw new Error('删除修订的正文位置已失效。')
      const group = deleted.get(revision.beforeBlockId) ?? []
      group.push({ block: revision.block, revision }); deleted.set(revision.beforeBlockId, group)
    }
  }
  const rows = blocks.flatMap(block => [...(deleted.get(block.id) ?? []), { block, revision: inserted.get(block.id) }])
  for (const [index, { revision }] of rows.entries()) if (revision) {
    const next = rows[index + 1]?.block
    if (!supportedRevisionParagraphSuccessor(next)) throw new Error('段落修订必须有可保留的后继正文段落。')
  }
  return rows
}

/** Apply selected decisions in markup order and reanchor remaining deletions
 * to the next live paragraph, even when decisions are made out of order. */
export function projectDocumentParagraphRevisions(rows: readonly DocumentParagraphRevisionRow[], ids: ReadonlySet<string>, decision: 'accept' | 'reject') {
  const blocks: DocumentBlock[] = [], revisions: DocumentParagraphRevision[] = []
  let nextLive: string | undefined
  for (let index = rows.length - 1; index >= 0; index--) {
    const { block, revision } = rows[index]!
    const decided = revision !== undefined && ids.has(revision.id)
    const visible = !revision || (revision.kind === DocRevisionKind.Insertion ? !decided || decision === 'accept' : decided && decision === 'reject')
    if (revision && !decided) {
      if (revision.kind === DocRevisionKind.Deletion) {
        if (!nextLive) throw new Error('删除修订缺少后继正文段落。')
        revisions.push({ ...revision, beforeBlockId: nextLive })
      } else revisions.push(revision)
    }
    if (visible) { blocks.push(block); nextLive = block.id }
  }
  return { blocks: blocks.reverse(), revisions: revisions.reverse() }
}

export function assertPendingParagraphRevisionsSurviveEdit(before: DocumentModel, after: DocumentModel, revisions: readonly DocumentParagraphRevision[],
  verifyTextEdit?: (before: DocumentBlock, after: DocumentBlock, revision: DocumentParagraphRevision) => void,
  archived?: ReadonlySet<string>): void {
  if (!revisions.length) return
  const key = (host?: DocumentAuxiliaryBlockHost) => host ? documentBlockHostId(host) : 'body'
  const previous = new Map(documentParagraphRevisionGroups(before, revisions).map(group => [key(group.host), group]))
  for (const group of documentParagraphRevisionGroups(after, revisions)) {
    const original = previous.get(key(group.host))
    const retained = archived?.size ? original?.blocks.filter(block => !archived.has(block.id)) : original?.blocks
    if (!documentSupportsParagraphRevisions(after) || !retained
      || retained.length !== group.blocks.length || retained.some((block, index) => block.id !== group.blocks[index]?.id)) {
      throw new Error('请先处理待定的整段修订，再改变对应内容区结构或添加关联对象。')
    }
    const old = new Map(retained.map(block => [block.id, block]))
    for (const { block, revision } of documentParagraphRevisionLayout(group.blocks, group.revisions)) {
      if (revision?.kind !== DocRevisionKind.Insertion) continue
      const source = old.get(block.id)
      if (equivalentModelData(source, block)) continue
      const { html: _html, ...metadata } = source?.metadata ?? {}
      if (!source || !verifyTextEdit || !equivalentModelData(source, block, ['runs', 'metadata'])
        || !equivalentModelData(block.metadata, block.metadata.html === undefined ? metadata : source.metadata)) {
        throw new Error('请先处理待定的整段插入修订，再改变其格式或结构。')
      }
      verifyTextEdit(source, block, revision)
    }
  }
}

export function refreshDocumentParagraphRevisionWordCount(model: DocumentModel): void {
  // Unchanged containers remain part of the same body statistics.
  model.wordCount = textTargets(model).reduce((count, target) => count + runText(blockAtPoint(model, target)!.runs).replace(/\s/gu, '').length, 0)
}
