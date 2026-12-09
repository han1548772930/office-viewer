import { expect, test } from 'vitest'
import type { PdfSnapshot } from '../src/api/pdf-facade.ts'
import { rebasePdfHistorySnapshots } from '../src/features/collaboration/pdf-history-rebase.ts'
import { normalizeContentObject } from '../src/features/pdf/pdf-content-object-model.ts'

function snapshot(left: string, right: string): PdfSnapshot {
  return { version: 1, id: 'contract-pdf', name: 'Contract.pdf', source: null, pages: [{
    id: 'page-1', sourceIndex: null, width: 600, height: 800, rotation: 0,
    contentObjects: [left, right].map((text, index) => ({ ...normalizeContentObject({
      kind: 'text', text, bounds: [.1, .1 + .2 * index, .5, .28 + .2 * index],
    }), id: `object-${index}`, basisRotation: 0 })),
  }] }
}

test('PDF compensating undo preserves a different object edited by a collaborator on the same page', () => {
  const prior = snapshot('Draft', 'Heading'), local = snapshot('Final', 'Heading'), confirmed = snapshot('Final', 'Peer heading')
  const result = rebasePdfHistorySnapshots(local, confirmed, [prior])
  expect(result[0]?.pages[0]?.contentObjects?.map(object => object.text)).toEqual(['Draft', 'Peer heading'])
  expect(confirmed.pages[0]?.contentObjects?.map(object => object.text)).toEqual(['Final', 'Peer heading'])
  expect(rebasePdfHistorySnapshots(local, { ...confirmed, source: new Blob(['%PDF']) }, [prior])).toEqual([])
})
