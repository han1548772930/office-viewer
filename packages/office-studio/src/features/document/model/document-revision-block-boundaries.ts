import type { DocumentBlock } from '../../../domain/model'
import type { DocumentBodyMarkerAnchor } from './document-body-marker-revisions'
import { blockAtPoint, runText, textTargets } from './document-model'
import { assertDocumentNoteReferenceBoundaryRank, type DocumentNoteReferenceOffset, documentNoteReferenceOffsets } from './document-note-boundary'
import { compareDocumentNoteBoundaries, remapDocumentNoteBoundaryParagraph } from './document-note-boundary-edit'
import { documentNoteBodyMarkerBoundaryCount, documentNoteBodyMarkerCollection, type DocumentNoteBodyMarker } from './document-note-body-marker'
import { isDocumentTextBoundary } from './document-story'

interface ParagraphBoundary {
  id: string
  text: string
  absoluteStart: number
  noteReferences: DocumentNoteReferenceOffset[]
  markers: DocumentNoteBodyMarker[]
}

export type DocumentRevisionBlockBoundaryEdit =
  | { kind: 'range'; before: ParagraphBoundary[]; after: ParagraphBoundary[]; start: DocumentBodyMarkerAnchor; end: DocumentBodyMarkerAnchor }
  | { kind: 'remove'; before: ParagraphBoundary[]; after: ParagraphBoundary[]; destination: DocumentBodyMarkerAnchor }

/** A mutation's actual paragraph/rank geometry, captured before its metadata is
 * changed. This is a transient edit journal, never a second document tree. */
export function documentRevisionParagraphBoundaries(blocks: readonly DocumentBlock[]): ParagraphBoundary[] {
  const model = { blocks: [...blocks] }, paragraphs: ParagraphBoundary[] = []
  let absoluteStart = 0
  for (const target of textTargets(model)) {
    const block = blockAtPoint(model, target)!, text = runText(block.runs)
    paragraphs.push({ id: block.id, text, absoluteStart,
      noteReferences: documentNoteReferenceOffsets(block.runs).map(reference => ({ ...reference })),
      markers: (documentNoteBodyMarkerCollection(block)?.markers ?? []).map(marker => ({ ...marker })) })
    absoluteStart += text.length + 1
  }
  return paragraphs
}

export function documentRevisionParagraphBoundary(paragraph: ParagraphBoundary, offset: number,
  noteReferenceCount?: number, bodyMarkerCount?: number, after = false): DocumentBodyMarkerAnchor {
  if (!isDocumentTextBoundary(paragraph.text, offset)) throw new RangeError('段落结构修订锚点不是 UTF-16 文字边界。')
  const rank = assertDocumentNoteReferenceBoundaryRank(paragraph.noteReferences, offset, noteReferenceCount)
  return { blockId: paragraph.id, offset, noteReferenceCount: rank,
    bodyMarkerCount: documentNoteBodyMarkerBoundaryCount(paragraph.markers, offset, rank, bodyMarkerCount, after) }
}

function paragraphFor(paragraphs: readonly ParagraphBoundary[], point: DocumentBodyMarkerAnchor): ParagraphBoundary {
  const paragraph = paragraphs.find(value => value.id === point.blockId)
  if (!paragraph) throw new RangeError('段落结构修订锚点缺少实际来源。')
  documentRevisionParagraphBoundary(paragraph, point.offset, point.noteReferenceCount, point.bodyMarkerCount)
  return paragraph
}

/** Preserve the source side of zero-width notes and symbols through both left
 * editor-block merges and right public-CR merges. Deleted points collapse at
 * the surviving boundary; rejecting a move does not recreate accepted text. */
export function mapDocumentRevisionBlockBoundary(point: DocumentBodyMarkerAnchor,
  edit: DocumentRevisionBlockBoundaryEdit): DocumentBodyMarkerAnchor | undefined {
  const source = edit.before.find(paragraph => paragraph.id === point.blockId)
  if (!source) return undefined
  documentRevisionParagraphBoundary(source, point.offset, point.noteReferenceCount, point.bodyMarkerCount)
  if (edit.kind === 'remove') {
    const destination = paragraphFor(edit.after, edit.destination)
    return documentRevisionParagraphBoundary(destination, edit.destination.offset,
      edit.destination.noteReferenceCount, edit.destination.bodyMarkerCount)
  }
  const first = paragraphFor(edit.before, edit.start), last = paragraphFor(edit.before, edit.end)
  const start = first.absoluteStart + edit.start.offset, end = last.absoluteStart + edit.end.offset
  const oldEnd = edit.before.at(-1)!.absoluteStart + edit.before.at(-1)!.text.length
  const newEnd = edit.after.at(-1)!.absoluteStart + edit.after.at(-1)!.text.length
  const insertedLength = newEnd - oldEnd + end - start
  if (end < start || insertedLength < 0) throw new RangeError('段落结构修订的替换几何无效。')
  const absolute = source.absoluteStart + point.offset
  const from = compareDocumentNoteBoundaries(absolute, point.noteReferenceCount, start, edit.start.noteReferenceCount)
    || (source.id === first.id ? point.bodyMarkerCount - edit.start.bodyMarkerCount : 0)
  const to = compareDocumentNoteBoundaries(absolute, point.noteReferenceCount, end, edit.end.noteReferenceCount)
    || (source.id === last.id ? point.bodyMarkerCount - edit.end.bodyMarkerCount : 0)
  const collapsed = start === end && edit.start.noteReferenceCount === edit.end.noteReferenceCount
    && edit.start.bodyMarkerCount === edit.end.bodyMarkerCount
  const mappedAbsolute = from < 0 ? absolute : to > 0 || to === 0 && !collapsed
    ? absolute + newEnd - oldEnd : start
  const fallback = edit.after.find(paragraph => mappedAbsolute >= paragraph.absoluteStart
    && mappedAbsolute <= paragraph.absoluteStart + paragraph.text.length)
  if (!fallback) throw new RangeError('段落结构修订锚点缺少合并后的实际段落。')
  const references = edit.before.flatMap(paragraph => paragraph.noteReferences.map(reference => ({ ...reference,
    startOffset: paragraph.absoluteStart + reference.startOffset, endOffset: paragraph.absoluteStart + reference.endOffset })))
  const sourceRank = edit.before.filter(paragraph => paragraph.absoluteStart < source.absoluteStart)
    .reduce((count, paragraph) => count + paragraph.noteReferences.length, point.noteReferenceCount)
  const moved = remapDocumentNoteBoundaryParagraph(references, absolute, sourceRank, edit.after,
    { paragraph: fallback, offset: mappedAbsolute - fallback.absoluteStart })
  const rank = assertDocumentNoteReferenceBoundaryRank(moved.paragraph.noteReferences, moved.offset, moved.rank)
  const preceding = new Set(edit.before.flatMap(paragraph => paragraph.markers.filter((_, index) =>
    paragraph.absoluteStart < source.absoluteStart || paragraph.id === source.id && index < point.bodyMarkerCount).map(marker => marker.id)))
  const bodyMarkerCount = moved.paragraph.markers.reduce((count, marker) => {
    const order = compareDocumentNoteBoundaries(marker.offset, marker.noteReferenceCount, moved.offset, rank)
    return count + Number(order < 0 || order === 0 && preceding.has(marker.id))
  }, 0)
  return documentRevisionParagraphBoundary(moved.paragraph, moved.offset, rank, bodyMarkerCount)
}
