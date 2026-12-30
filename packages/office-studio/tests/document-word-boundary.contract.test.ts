import { describe, expect, it } from 'vitest'
import { documentNextWordBoundaryOffset, documentWordBoundaryAt } from '../src/features/document/model/document-word-boundary.ts'
import { executeDocumentCommand } from '../src/features/document/commands/document-commands.ts'
import { createBlankDocument } from '../src/domain/model.ts'

describe('Docs Univer 1.6.3 word boundary & word delete contracts', () => {
  it('selects the word at its start offset instead of the preceding space', () => {
    const text = 'hello world'
    expect(documentWordBoundaryAt(text, 6)).toEqual({ start: 6, end: 11 })
    expect(documentWordBoundaryAt(text, 5)).toEqual({ start: 5, end: 6 })
    expect(documentWordBoundaryAt(text, 0)).toEqual({ start: 0, end: 5 })
    expect(documentWordBoundaryAt(text, 11)).toEqual({ start: 6, end: 11 })
  })

  it('jumps word boundaries cleanly across whitespace', () => {
    const text = 'alpha   beta  gamma'
    expect(documentNextWordBoundaryOffset(text, 0, 'right')).toBe(5)
    expect(documentNextWordBoundaryOffset(text, 5, 'right')).toBe(12)
    expect(documentNextWordBoundaryOffset(text, 12, 'right')).toBe(19)
    expect(documentNextWordBoundaryOffset(text, 19, 'left')).toBe(14)
    expect(documentNextWordBoundaryOffset(text, 14, 'left')).toBe(8)
    expect(documentNextWordBoundaryOffset(text, 8, 'left')).toBe(0)
  })

  it('deletes words forward and backward through doc.command.delete and merges at paragraph edges', () => {
    const model = createBlankDocument('d1', 'Doc')
    model.blocks = [
      { id: 'b1', type: 'paragraph', runs: [{ id: 'r1', text: 'alpha beta' }], metadata: {} },
      { id: 'b2', type: 'paragraph', runs: [{ id: 'r2', text: 'gamma' }], metadata: {} },
    ]
    const afterBack = executeDocumentCommand(
      model,
      { anchor: { blockId: 'b1', offset: 10 }, focus: { blockId: 'b1', offset: 10 } },
      { id: 'doc.command.delete', direction: -1, granularity: 'word' },
    )
    expect(model.blocks[0]!.runs[0]!.text).toBe('alpha ')
    expect(afterBack.focus).toEqual({ blockId: 'b1', offset: 6 })

    const afterForward = executeDocumentCommand(
      model,
      { anchor: { blockId: 'b1', offset: 0 }, focus: { blockId: 'b1', offset: 0 } },
      { id: 'doc.command.delete', direction: 1, granularity: 'word' },
    )
    expect(model.blocks[0]!.runs.map(run => run.text).join('')).toBe(' ')
    expect(afterForward.focus).toEqual({ blockId: 'b1', offset: 0 })

    // At block start, Ctrl+Backspace falls through to paragraph merge.
    executeDocumentCommand(
      model,
      { anchor: { blockId: 'b2', offset: 0 }, focus: { blockId: 'b2', offset: 0 } },
      { id: 'doc.command.delete', direction: -1, granularity: 'word' },
    )
    expect(model.blocks).toHaveLength(1)
    expect(model.blocks[0]!.runs.map(run => run.text).join('')).toBe(' gamma')
  })
})
