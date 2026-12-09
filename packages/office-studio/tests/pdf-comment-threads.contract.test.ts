import { describe, expect, it } from 'vitest'
import { pdfCommentThreads, type PdfPanelAnnotation } from '../src/features/pdf/pdf-comment-threads.ts'

function note(id: string, pageId = 'p1', parentId?: string, resolved = false): PdfPanelAnnotation {
  return { id, pageId, pageNumber: pageId === 'p1' ? 1 : 2, kind: 'text', bounds: [0, 0, .1, .1],
    color: [1, 1, 0], opacity: 1, lineWidth: 1, parentId, resolved, content: id, author: '', quads: [], strokes: [] }
}

describe('PDF comment panel threads', () => {
  it('keeps nested and out-of-order replies with their root and prioritizes unresolved threads', () => {
    const records = [note('closed', 'p1', undefined, true), note('nested', 'p1', 'reply'), note('reply', 'p1', 'root'), note('root')]
    const threads = pdfCommentThreads(records)
    expect(threads.map(thread => thread.root.id)).toEqual(['root', 'closed'])
    expect(threads[0]?.replies.map(reply => reply.id)).toEqual(['nested', 'reply'])
    expect(threads.flatMap(thread => [thread.root, ...thread.replies])).toHaveLength(records.length)
  })

  it('isolates duplicate source annotation identities on different displayed pages', () => {
    const threads = pdfCommentThreads([note('root'), note('root', 'p2'), note('reply', 'p2', 'root'), note('reply', 'p1', 'root')])
    expect(threads).toHaveLength(2)
    expect(threads[0]?.replies.map(reply => reply.pageId)).toEqual(['p1'])
    expect(threads[1]?.replies.map(reply => reply.pageId)).toEqual(['p2'])
    expect(threads[0]?.key).not.toBe(threads[1]?.key)
  })

  it('preserves orphaned and cyclic native replies without looping or dropping items', () => {
    const records = [note('orphan', 'p1', 'missing'), note('child', 'p1', 'orphan'), note('a', 'p1', 'b'), note('b', 'p1', 'a'), note('self', 'p1', 'self')]
    const threads = pdfCommentThreads(records)
    expect(threads).toHaveLength(3)
    expect(threads.flatMap(thread => [thread.root, ...thread.replies]).map(item => item.id).sort()).toEqual(records.map(item => item.id).sort())
    expect(threads.find(thread => thread.root.id === 'orphan')?.replies.map(reply => reply.id)).toEqual(['child'])
  })
})
