import assert from 'node:assert/strict'
import { test } from 'vitest'
import { normalizeContentObject, type NativePdfContentObject, type PdfContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import { changePdfPageNumbers, DEFAULT_PDF_PAGE_NUMBER_SETTINGS, isPdfPageNumberObject, selectPdfPageNumberIds,
  type PdfPageNumberChange } from '../src/features/pdf/pdf-page-numbering.ts'
import type { PdfPage } from '../src/features/pdf/pdf-page-plan.ts'

const pages: readonly PdfPage[] = [
  { id: 'cover', sourceIndex: null, width: 595, height: 842, rotation: 0 },
  { id: 'body', sourceIndex: 2, width: 120, height: 240, rotation: 90 },
  { id: 'end', sourceIndex: 3, width: 595, height: 842, rotation: 0 },
]
const nativeObjects = new Map<number, readonly NativePdfContentObject[]>()

function field(page: PdfPage): PdfContentObject | undefined {
  return page.contentObjects?.find(isPdfPageNumberObject)
}

test('PDF page-number ranges use physical sequence even for non-contiguous selections', () => {
  assert.deepEqual(selectPdfPageNumberIds({ pages }, 'custom', '3,1'), ['cover', 'end'])
  assert.deepEqual(selectPdfPageNumberIds({ pages, selectedPageIds: ['end', 'cover'] }, 'selection'), ['cover', 'end'])
  assert.throws(() => selectPdfPageNumberIds({ pages }, 'custom', ''))
  assert.throws(() => selectPdfPageNumberIds({ pages, selectedPageIds: ['missing'] }, 'selection'))

  const change: PdfPageNumberChange = { type: 'apply', pageIds: ['end', 'cover'],
    settings: { ...DEFAULT_PDF_PAGE_NUMBER_SETTINGS, start: 4, format: 'upperRoman' } }
  const next = changePdfPageNumbers(pages, change, nativeObjects)
  assert.equal(field(next[0]!)?.text, 'IV')
  assert.equal(field(next[2]!)?.text, 'V')
  assert.equal(next[1], pages[1])
  assert.notEqual(field(next[0]!)?.id, field(next[2]!)?.id)
  assert.equal(changePdfPageNumbers(next, change, nativeObjects), next)
  assert.equal(pages[0]?.contentObjects, undefined)
})

test('editing rebuilt native fields preserves identities and removal retains ordinary native text', () => {
  const numbered = changePdfPageNumbers(pages, { type: 'apply', pageIds: ['body'], settings: DEFAULT_PDF_PAGE_NUMBER_SETTINGS }, nativeObjects)
  const initial = field(numbered[1]!)!
  const ordinary = { ...normalizeContentObject({ kind: 'text', bounds: [0.25, 0.25, 0.5, 0.5], text: '1' }),
    id: 'invoice-page-mark', rotation: 90 as const, sourceIndex: 2 }
  const inspected = new Map<number, readonly NativePdfContentObject[]>([[2, [ordinary, { ...initial, rotation: 90, sourceIndex: 2 }]]])
  const updated = changePdfPageNumbers(pages, { type: 'apply', pageIds: ['body'],
    settings: { start: 9, position: 'header-right', format: 'lowerRoman', fontSize: 10 } }, inspected)
  assert.deepEqual(updated[1]?.contentObjects?.map(object => [object.id, object.text]), [['invoice-page-mark', '1'], [initial.id, 'ix']])
  const removed = changePdfPageNumbers(updated, { type: 'remove', pageIds: ['body', 'end'] }, inspected)
  assert.deepEqual(removed[1]?.contentObjects?.map(object => object.id), ['invoice-page-mark'])
  assert.equal(removed[2], pages[2])
  assert.equal(changePdfPageNumbers(removed, { type: 'remove', pageIds: ['body'] }, inspected), removed)
})

test('page-number placement uses the displayed dimensions and rotation basis of a cropped page', () => {
  const next = changePdfPageNumbers(pages, { type: 'apply', pageIds: ['body'],
    settings: { start: 27, format: 'upperLetter', position: 'footer-right', fontSize: 10 } }, nativeObjects)
  const number = field(next[1]!)!
  assert.equal(number.text, 'AA')
  assert.equal(number.basisRotation, 90)
  assert.equal(number.alignment, 'right')
  assert.equal(number.bounds[2], (240 - 18) / 240)
  assert.equal(number.bounds[3], (120 - 18) / 120)
  assert.ok(number.bounds[0] > 0.75)
})

test('an invalid whole selection or a frame too small for a page number leaves every input page unchanged', () => {
  const miniature = [...pages, { id: 'ticket', sourceIndex: null, width: 12, height: 36, rotation: 0 as const }]
  const change: PdfPageNumberChange = { type: 'apply', pageIds: ['cover', 'ticket'], settings: DEFAULT_PDF_PAGE_NUMBER_SETTINGS }
  assert.throws(() => changePdfPageNumbers(miniature, change, nativeObjects), RangeError)
  assert.throws(() => changePdfPageNumbers(pages, { ...change, pageIds: ['body', 'body'] }, nativeObjects), TypeError)
  assert.throws(() => changePdfPageNumbers(pages, { ...change, pageIds: ['body', 'end'],
    settings: { ...DEFAULT_PDF_PAGE_NUMBER_SETTINGS, start: Number.MAX_SAFE_INTEGER } }, nativeObjects), RangeError)
  assert.ok(miniature.every(page => page.contentObjects === undefined))
})
