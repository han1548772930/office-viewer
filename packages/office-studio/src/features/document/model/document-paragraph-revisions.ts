import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { OFFICE_EMBEDDED_DOC_BLOCK } from '../../../domain/office-embedded-anchor'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'
import { documentBookmarkMetadata } from './document-bookmark-anchors'
import { documentStoredBlockHosts } from './document-block-host'
import { runText } from './document-model'
import { DOCUMENT_STORY_KEYS } from './document-story'

interface ParagraphRevisionAuthor { id: string; author: string; authorId?: string; date?: string }
export type DocumentParagraphRevision = ParagraphRevisionAuthor & (
  | { kind: 'insertion'; blockId: string }
  | { kind: 'deletion'; block: DocumentBlock; beforeBlockId: string }
)
export interface DocumentParagraphRevisionRow { block: DocumentBlock; revision?: DocumentParagraphRevision }

export function supportedRevisionParagraph(block: DocumentBlock): boolean {
  return (block.type === 'paragraph' || block.type === 'heading') && !block.children?.length && !block.columns && !block.list
    && !block.checklist && !block.sectionBreak && !block.metadata.documentTextFields && !block.metadata.nativeFieldSource && !block.metadata.nativeComplexInlineBreak
    && !block.metadata[OFFICE_EMBEDDED_DOC_BLOCK] && !block.metadata.codeBlock
    && block.runs.every(run => !/[\uFFFC\r\u2029]/u.test(run.text) && !run.href && !run.metadata?.link
      && !run.metadata?.note && !run.metadata?.noteReference && !run.metadata?.footnoteId && !run.metadata?.endnoteId
      && !run.metadata?.noteBodyMarker && !run.metadata?.shapeAtom && !run.metadata?.chartAtom && !run.metadata?.imageAtom
      && !run.metadata?.latexFormula && !run.metadata?.univerBodyHyperlinkSource
      && !run.metadata?.univerBodyCustomBlock && !run.metadata?.univerBodyDrawingSource)
}

const record = (value: unknown) => value && typeof value === 'object' ? value as Record<string, unknown> : {}
const nonempty = (value: unknown) => Array.isArray(value) && value.length > 0

/** Paragraph snapshots cannot yet carry an independent graph of story, range or part owners. */
export function documentSupportsParagraphRevisions(model: DocumentModel): boolean {
  const retained = record(record(model.metadata?.univerBodySource).body)
  return !(model.contentControls?.length || model.customXmlParts?.length || model.shapes?.length || model.charts?.length || model.watermark
    || Object.keys(model.comments ?? {}).length || Object.keys(model.footnotes ?? {}).length || Object.keys(model.endnotes ?? {}).length
    || documentStoredBlockHosts(model).some(host => host.blocks.length) || documentBookmarkMetadata(model.metadata).length
    || nonempty(record(model.metadata?.nativeBookmarkSource).unmapped) || nonempty(record(model.metadata?.nativeStoryOwnerSource).unmapped)
    || nonempty(record(model.metadata?.nativeContentControlSource).unmapped) || nonempty(model.metadata?.nativeDocumentDrawings)
    || model.metadata?.documentMailMergeConnection || nonempty(model.metadata?.documentTextFields)
    || Object.values(model.sectionHeaderFooters ?? {}).some(section => section.pageFields?.length || DOCUMENT_STORY_KEYS.some(key => section[key]))
    || [retained.customRanges, retained.customDecorations, retained.docxRawBlocks].some(nonempty))
}

export function paragraphRevisionBlockId(change: DocumentParagraphRevision): string {
  return change.kind === 'insertion' ? change.blockId : change.block.id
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
    if (revision.kind === 'insertion') {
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
    if (!next || !supportedRevisionParagraph(next)) throw new Error('段落修订必须有可合并的后继正文段落。')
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
    const visible = !revision || (revision.kind === 'insertion' ? !decided || decision === 'accept' : decided && decision === 'reject')
    if (revision && !decided) {
      if (revision.kind === 'deletion') {
        if (!nextLive) throw new Error('删除修订缺少后继正文段落。')
        revisions.push({ ...revision, beforeBlockId: nextLive })
      } else revisions.push(revision)
    }
    if (visible) { blocks.push(block); nextLive = block.id }
  }
  return { blocks: blocks.reverse(), revisions: revisions.reverse() }
}

export function assertPendingParagraphRevisionsSurviveEdit(before: DocumentModel, after: DocumentModel, revisions: readonly DocumentParagraphRevision[]): void {
  if (!revisions.length) return
  if (!documentSupportsParagraphRevisions(after) || !after.blocks.every(supportedRevisionParagraph) || before.blocks.length !== after.blocks.length
    || before.blocks.some((block, index) => block.id !== after.blocks[index]?.id)) {
    throw new Error('请先处理待定的整段修订，再改变正文结构或添加关联对象。')
  }
  const old = new Map(before.blocks.map(block => [block.id, block]))
  for (const { block, revision } of documentParagraphRevisionLayout(after.blocks, revisions)) if (revision?.kind === 'insertion'
    && !equivalentModelData(old.get(block.id), block)) throw new Error('请先处理待定的整段插入修订，再编辑该段。')
}

export function refreshDocumentParagraphRevisionWordCount(model: DocumentModel): void {
  // Structural revisions are limited to plain top-level paragraphs.
  model.wordCount = model.blocks.reduce((count, block) => count + runText(block.runs).replace(/\s/gu, '').length, 0)
}
