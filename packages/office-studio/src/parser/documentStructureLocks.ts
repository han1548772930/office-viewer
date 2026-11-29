import type { DocumentStoryContent } from '../domain/model'
import { documentTextFieldParagraphs } from '../features/document/model/document-text-fields'
import { isDocumentTextBoundary } from '../features/document/model/document-story'
import { documentStoryDisplayToInputOffset, documentStoryInputToDisplayOffset, projectDocumentStoryBlocks } from '../features/document/model/document-story-blocks'

/** Snapshot coordinates before layout-table decorators leave the native tree. */
export function captureDocumentStructureLocks(content: DocumentStoryContent, pageFields: boolean) {
  if (!content.locks?.length || !content.blocks) return undefined
  const paragraphs = documentTextFieldParagraphs({ blocks: content.blocks })
  const projection = projectDocumentStoryBlocks(content, pageFields ? 'literal' : 'display')
  const boundary = (input: number, affinity: 'start' | 'end') => {
    if (!Number.isSafeInteger(input) || input < 0) throw new RangeError('DOCX 结构内容锁偏移无效。')
    const offset = documentStoryInputToDisplayOffset(projection, input, affinity)
    if (!isDocumentTextBoundary(projection.displayText, offset)) throw new RangeError('DOCX 结构内容锁拆分了 UTF-16 字符。')
    const paragraph = paragraphs.find(paragraph => offset >= paragraph.absoluteStart && offset <= paragraph.absoluteEnd)
    if (!paragraph) throw new RangeError('DOCX 结构内容锁没有真实段落端点。')
    return { id: paragraph.block.id, offset: offset - paragraph.absoluteStart }
  }
  const locks = content.locks.map(lock => {
    if (lock.endOffset < lock.startOffset) throw new RangeError('DOCX 结构内容锁端点顺序相反。')
    return { lock, start: boundary(lock.startOffset, 'start'), end: boundary(lock.endOffset, 'end') }
  })
  return {
    // A decorator with an actual endpoint owns that lock. A lock spanning
    // decorators can safely retain its original authored paragraph endpoints.
    ownedParagraphs: new Set(locks.flatMap(lock => [lock.start.id, lock.end.id])),
    rebase(current: DocumentStoryContent) {
      const projection = projectDocumentStoryBlocks(current, pageFields ? 'literal' : 'display')
      const paragraphs = new Map(documentTextFieldParagraphs({ blocks: current.blocks! }).map(paragraph => [paragraph.block.id, paragraph]))
      const map = (boundary: { id: string; offset: number }, affinity: 'start' | 'end') => {
        const paragraph = paragraphs.get(boundary.id)
        if (!paragraph || !isDocumentTextBoundary(paragraph.text, boundary.offset)) throw new RangeError('DOCX 结构重建丢失了内容锁端点。')
        return documentStoryDisplayToInputOffset(projection, paragraph.absoluteStart + boundary.offset, affinity)
      }
      current.locks = locks.map(({ lock, start, end }) => ({ ...lock, startOffset: map(start, 'start'), endOffset: map(end, 'end') }))
    },
  }
}
