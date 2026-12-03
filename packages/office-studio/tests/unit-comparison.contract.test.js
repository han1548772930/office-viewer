import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankDocument, createBlankWorkbook } from '../src/domain/model.ts'
import { documentToPublicSnapshot } from '../src/api/document-output.ts'
import { prepareOfficeUnitComparison } from '../src/features/history/unit-comparison.ts'
import { comparisonSequencePairs } from '../src/features/history/comparison-sequence.ts'

function book() { const model = createBlankWorkbook(); model.id = 'compare-book'; model.sheets[0].id = 'sheet-a'; model.activeSheetId = 'sheet-a'; model.sheets[0].cells = {}; return model }
const cell = (row, col, value) => ({ row, col, value, display: String(value), dataType: 'number' })
const prepare = (leftData, rightData, type = 2, extra = {}) => prepareOfficeUnitComparison({ comparisonId: 'compare', unitId: type === 2 ? 'compare-book' : 'compare-doc', type, fidelity: 'snapshot', leftData, rightData, ...extra })
test('prepared queries provide semantic cell values, paging, scope and detached immutable results', () => {
  const left = book(), right = structuredClone(left)
  right.sheets[0].cells.A1 = cell(0, 0, 10); right.sheets[0].cells.B2 = cell(1, 1, 20)
  const comparison = prepare(left, right)
  right.sheets[0].cells.A1.value = 999
  const full = comparison.query({ entityTypes: ['cell'], scope: { entityType: 'worksheet', stableId: 'sheet-a' }, detail: 'full', limit: 1 })
  assert.equal(full.page.matched, 2); assert.equal(full.page.hasMore, true); assert.equal(full.summary.insert, 2)
  assert.equal(full.items[0].values.right.value, 10)
  full.items[0].values.right.value = -1
  assert.equal(comparison.query({ entityTypes: ['cell'], detail: 'full' }).items[0].values.right.value, 10)
  assert.equal(comparison.query({ search: '20', entityTypes: ['cell'], limit: 10 }).page.matched, 1)
  assert.equal(comparison.query({ offset: 1, limit: 1 }).page.hasMore, false)
  assert.ok(!comparison.query({ detail: 'summary' }).items[0].values)
  assert.deepEqual(comparison.query({ detail: 'summary' }).items[0].changes, [])
})
test('row identity separates insertion from shifted values and exposes a reusable axis alignment', () => {
  const left = book(); left.sheets[0].cells.A1 = cell(0, 0, 5)
  const right = structuredClone(left); right.sheets[0].cells = { A2: cell(1, 0, 5) }
  right.sheets[0].metadata = { officeAxisIdentity: { row: [{ origin: 'insert-1', first: 0, length: 1 }, { origin: 'original', first: 0, length: 1048575 }], column: [{ origin: 'original', first: 0, length: 16384 }] } }
  const result = prepare(left, right).query({ detail: 'full' })
  assert.equal(result.items.filter(item => item.entityType === 'cell').length, 0)
  assert.ok(result.productContext.sheets[0].rows.some(run => run.leftStart === null && run.rightStart === 0 && run.count === 1))
  assert.ok(result.productContext.sheets[0].rows.some(run => run.leftStart === 0 && run.rightStart === 1 && run.count === 1048575))
})
test('fragmented axis identity is validated and invalid history cannot poison the snapshot fallback', () => {
  const left = book(), right = structuredClone(left)
  const invalid = { row: [{ origin: 'original', first: 0, length: 10 }, { origin: 'original', first: 0, length: 1048566 }], column: [{ origin: 'original', first: 0, length: 16384 }] }
  right.sheets[0].metadata = { officeAxisIdentity: invalid }
  assert.throws(() => prepare(left, right), /身份重复/)
  delete right.sheets[0].metadata
  const mutation = { kind: 'set', path: [{ kind: 'key', value: 'sheets' }, { kind: 'id', value: 'sheet-a' }, { kind: 'key', value: 'metadata' }, { kind: 'key', value: 'officeAxisIdentity' }], value: invalid }
  const result = prepare(left, right, 2, { fidelity: 'history', rightChangesets: [{ mutations: [mutation] }] }).query()
  assert.equal(result.diagnostics.readiness, 'degraded'); assert.deepEqual(result.diagnostics.unsupportedMutationIds, ['unknown-mutation'])
})
test('an insertion does not mark surviving sheets moved; explicit history moves that return to their original order are no-ops', () => {
  const left = book(), second = structuredClone(left.sheets[0]); second.id = 'sheet-b'; second.name = 'B'; left.sheets.push(second)
  const right = structuredClone(left), inserted = structuredClone(second); inserted.id = 'sheet-new'; inserted.name = 'New'; right.sheets.unshift(inserted)
  const move = { kind: 'move', path: [{ kind: 'key', value: 'sheets' }], id: 'sheet-b', beforeId: 'sheet-a' }
  assert.equal(prepare(left, right, 2, { fidelity: 'history', rightChangesets: [{ mutations: [move, { ...move, beforeId: null }] }] }).query().summary.moved, 0)
  const swapped = structuredClone(left); swapped.sheets.reverse()
  assert.equal(prepare(left, swapped, 2, { fidelity: 'history', rightChangesets: [{ mutations: [move] }] }).query().items.filter(item => item.entityType === 'worksheet' && item.moved).length, 1)
})
function doc(texts) {
  const model = createBlankDocument(); model.id = 'compare-doc'
  const seed = model.blocks[0]
  model.blocks = texts.map((text, index) => ({ ...structuredClone(seed), id: 'p-' + index, runs: [{ ...structuredClone(seed.runs[0]), id: 'r-' + index, text }] }))
  return model
}
test('public documents align inserted paragraphs and retain multiple UTF-16 text edits', () => {
  const left = documentToPublicSnapshot(doc(['First', '中文 😀 middle end', 'Last']), 0), right = documentToPublicSnapshot(doc(['Intro', 'First', '中文 😀 changed finish', 'Last']), 0)
  // Plain upstream snapshots carry no local authoritative block/run identity.
  delete left.officeStudio; delete right.officeStudio
  const result = prepare(left, right, 1).query({ detail: 'full' }), paragraphs = result.items.filter(item => item.entityType === 'paragraph')
  assert.equal(paragraphs.filter(item => item.kind === 'insert').length, 1)
  assert.equal(paragraphs.filter(item => item.kind === 'update').length, 1)
  assert.equal(result.summary.moved, 0)
  const segments = paragraphs.find(item => item.kind === 'update').changes.find(change => change.path.includes('text')).segments
  assert.equal(segments.left.map(segment => segment.text).join(''), '中文 😀 middle end')
  assert.equal(segments.right.map(segment => segment.text).join(''), '中文 😀 changed finish')
  assert.equal(result.productContext.paragraphAlignment.filter(item => item.presence === 'paired').length, 3)
})
test('large repeated paragraph sequences remain ordered without a full quadratic matrix or argument overflow', () => {
  const left = Array.from({ length: 8000 }, (_, index) => index % 20 === 0 ? 'anchor-' + index : 'repeat-' + index % 7)
  const right = [...left.slice(0, 100), 'intro', ...left.slice(100, 6000), 'later', ...left.slice(6000)]
  const pairs = comparisonSequencePairs(left, right)
  assert.equal(pairs.length, left.length)
  assert.ok(pairs.every(([a, b], at) => left[a] === right[b] && (at === 0 || a > pairs[at - 1][0] && b > pairs[at - 1][1])))
  const repeated = Array(200000).fill('same')
  assert.equal(comparisonSequencePairs(repeated, ['intro', ...repeated]).length, repeated.length)
})
test('unknown history IDs, stale metadata and invalid query values remain observable', () => {
  const result = prepare(book(), book(), 2, { fidelity: 'history', stale: true, commonBaseRevision: 9, leftChangesets: [{ id: 'unknown-upstream-command', mutations: [{ id: 'unsupported-mutation' }] }] })
  assert.equal(result.query().stale, true); assert.equal(result.query().commonBaseRevision, 9)
  assert.deepEqual(result.query().diagnostics.unsupportedMutationIds, ['unsupported-mutation'])
  for (const query of [{ limit: -1 }, { offset: 0.5 }, { detail: 'everything' }, { kinds: ['move'] }, { entityTypes: ['not-a-type'] }, { scope: { entityType: 'worksheet', stableId: '' } }]) assert.throws(() => result.query(query))
})
