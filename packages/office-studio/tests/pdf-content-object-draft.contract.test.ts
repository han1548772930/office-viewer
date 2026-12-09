import { describe, expect, it } from 'vitest'
import { normalizeContentObject, type PdfContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import { pdfContentObjectDraftUpdate, type PdfContentObjectDraftContext } from '../src/features/pdf/pdf-content-object-draft.ts'

function context(): PdfContentObjectDraftContext {
  const object: PdfContentObject = Object.freeze({ ...normalizeContentObject({ kind: 'table', bounds: [.1, .2, .8, .6],
    body: { kind: 'table', rowCount: 1, columnCount: 1, cells: [{ id: 'cell', text: 'Saved content' }], columnSizes: [100], rowSizes: [40], merges: [] },
  }), id: 'object', basisRotation: 0 })
  return { owner: {}, object, pageId: 'page', objectId: object.id, revision: 4, width: 400, height: 500, rotation: 0 }
}

describe('PDF object property draft reconciliation', () => {
  it('keeps user input across unrelated revisions with shared or reconstructed identical author data', () => {
    const before = context()
    expect(pdfContentObjectDraftUpdate(before, { ...before, revision: 5 }, true)).toBe('retain')
    const reconstructed = structuredClone(before.object)
    expect(pdfContentObjectDraftUpdate(before, { ...before, revision: 7, object: reconstructed }, true)).toBe('retain')
    expect(before.revision).toBe(4)
    expect(before.object.body?.kind === 'table' && before.object.body.cells[0]?.text).toBe('Saved content')
  })

  it.each(['identity', 'page', 'object'] as const)('starts a fresh draft at the %s ownership boundary', reason => {
    const before = context(), after = { ...before, revision: 5 }
    if (reason === 'identity') after.owner = {}
    else if (reason === 'page') after.pageId = 'other-page'
    else after.objectId = 'other-object'
    expect(pdfContentObjectDraftUpdate(before, after, true)).toBe('reset')
  })

  it.each(['width', 'height', 'rotation', 'bounds', 'font', 'cell'] as const)('preserves a conflicting draft when %s changes', reason => {
    const before = context(), after = { ...before, revision: 5 }
    if (reason === 'width') after.width = 450
    else if (reason === 'height') after.height = 650
    else if (reason === 'rotation') after.rotation = 90
    else if (reason === 'bounds') after.object = { ...before.object, bounds: [.2, .3, .7, .8] }
    else if (reason === 'font') after.object = { ...before.object, fontSize: 17 }
    else {
      const object = structuredClone(before.object)
      if (object.body?.kind !== 'table') throw new Error('Expected table fixture')
      object.body = { ...object.body, cells: object.body.cells.map(cell => ({ ...cell, text: 'Concurrent content' })) }
      after.object = object
    }
    expect(pdfContentObjectDraftUpdate(before, after, true)).toBe('conflict')
    expect(pdfContentObjectDraftUpdate(before, after, false)).toBe('reset')
  })

  it('ignores record key order but detects added or removed author values', () => {
    const before = context()
    const object = Object.fromEntries(Object.entries(before.object).reverse()) as unknown as PdfContentObject
    expect(pdfContentObjectDraftUpdate(before, { ...before, revision: 5, object }, true)).toBe('retain')
    expect(pdfContentObjectDraftUpdate(before, { ...before, object: { ...object, underline: true } }, true)).toBe('conflict')
  })
})
