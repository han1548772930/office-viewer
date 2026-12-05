// Host packing/ownership drafts; no Rust bidi or font algorithm is mocked as acceptance.
import assert from 'node:assert/strict'
import { test } from 'vitest'
import { estimateDocumentShapingMemory } from '../src/compute/document-text-tasks.ts'
import { DocumentTextPreparation } from '../src/features/document/layout/document-text-preparation.ts'

const base = { measure: text => text.length * 8 }
const context = { documentId: 'packed-document', modelRevision: 7 }
function clientFixture(onTask = () => {}) {
  const calls = [], outputs = []
  const client = { submit(task, options) {
    const packet = structuredClone(task, { transfer: [task.text.buffer, task.paragraphs.buffer, task.directions.buffer] })
    calls.push({ task: packet, options }); onTask(packet)
    const output = { kind: 'documentBidi', unicodeVersion: '17.0.0', levels: new Uint8Array(packet.text.length),
      baseLevels: new Uint8Array(packet.text.length), paragraphLevels: new Uint8Array(packet.directions.length) }
    outputs.push(output)
    return { promise: Promise.resolve({ ...context, type: 'result', requestId: 'packing-' + calls.length, output,
      metrics: { inputBytes: packet.text.byteLength + packet.paragraphs.byteLength + packet.directions.byteLength,
        boundary: { inputCopies: 3, outputCopies: 3 }, transport: { inputTransfers: 3, outputTransfers: 3 } } }) }
  } }
  return { client, calls, outputs }
}

test('bidi packing preserves UTF-16 and direction vectors, and reports host copies separately', async () => {
  const fixture = clientFixture(), preparation = new DocumentTextPreparation(fixture.client), metrics = []
  const texts = ['A😀', 'אב'], directions = ['ltr', 'rtl']
  try {
    const result = await preparation.layout(measurer => texts.map((text, index) => measurer.bidi(text, directions[index])), base,
      { ...context, onMetrics: value => metrics.push(value) })
    assert.equal(fixture.calls.length, 1)
    const { task, options } = fixture.calls[0]
    assert.deepEqual([...task.text], [65, 0xD83D, 0xDE00, 0x05D0, 0x05D1])
    assert.deepEqual([...task.paragraphs], [0, 3, 3, 2]); assert.deepEqual([...task.directions], [1, 2])
    assert.equal(options.ownership, 'transfer')
    assert.deepEqual(metrics[0].preparation, { inputCopies: 3, inputBytes: 10 + 16 + 2, outputCopies: 4, outputBytes: 10 })
    assert.deepEqual(metrics[0].metrics.boundary, { inputCopies: 3, outputCopies: 3 })
    fixture.outputs[0].levels.fill(8); fixture.outputs[0].baseLevels.fill(8)
    assert.deepEqual(result.map(value => [...value.levels]), [[0, 0, 0], [0, 0]])
    assert.deepEqual(result.map(value => [...value.baseLevels]), [[0, 0, 0], [0, 0]])
    await preparation.layout(measurer => texts.map((text, index) => measurer.bidi(text, directions[index])), base, context)
    assert.equal(fixture.calls.length, 1)
  } finally { preparation.dispose() }
})

test('cache budget rejects an oversized paragraph before packing or submitting a WASM task', async () => {
  const fixture = clientFixture(), preparation = new DocumentTextPreparation(fixture.client, 128)
  try {
    await assert.rejects(preparation.layout(measurer => measurer.bidi('A'.repeat(1000)), base, context), error => error.code === 'DOC_TEXT_MEMORY_LIMIT')
    assert.equal(fixture.calls.length, 0)
  } finally { preparation.dispose() }
  for (const budget of [0, -1, NaN, Infinity, 1.5]) assert.throws(() => new DocumentTextPreparation(fixture.client, budget), RangeError)
})

test('metric observers cannot publish a layout after replacing its owner', async () => {
  const fixture = clientFixture(), preparation = new DocumentTextPreparation(fixture.client)
  try {
    await assert.rejects(preparation.layout(measurer => measurer.bidi('abc'), base,
      { ...context, onMetrics: () => preparation.clear() }), error => error.code === 'DOC_TEXT_STALE')
  } finally { preparation.dispose() }
})

test('captured bidi and shape measurers reject use after disposal', () => {
  const fixture = clientFixture(), preparation = new DocumentTextPreparation(fixture.client), measurer = preparation.measurer(base)
  preparation.dispose()
  assert.throws(() => measurer.bidi('abc'), error => error.code === 'DOC_TEXT_DISPOSED')
  assert.throws(() => measurer.shape('abc', '12px Aptos', 'ltr'), error => error.code === 'DOC_TEXT_DISPOSED')
})

test('oversized first shaping input rejects before copying the registered font or submitting', async () => {
  const text = 'abc', before = 'before', after = 'after'
  const bytes = new Uint8Array([0, 1, 2, 3])
  const font = { asset: { id: 'font', sha256: 'fixture-font' }, bytes }
  let copies = 0, submissions = 0
  bytes.slice = () => { copies++; return new Uint8Array(bytes) }
  const { estimatedPeakBytes } = estimateDocumentShapingMemory({ textUnits: text.length + before.length + after.length,
    segmentCount: 1, fontBytesLength: bytes.byteLength, faceIndex: 0, fontSizePx: 16 })
  const preparation = new DocumentTextPreparation({ memoryBudgetBytes: estimatedPeakBytes - 1, submit() {
    submissions++
    throw new Error('Oversized shaping input must be rejected before submit')
  } })
  try {
    await assert.rejects(preparation.layout(measurer => measurer.shape(text, '16px Fixture', 'ltr', { before, after }), base,
      { ...context, fonts: { find: () => font, resolveFont: value => value } }), error => error.code === 'DOC_TEXT_MEMORY_LIMIT')
    assert.equal(copies, 0)
    assert.equal(submissions, 0)
  } finally { preparation.dispose() }
})

test('clearing the layout drops font resolution through previously captured measurers', async () => {
  const fixture = clientFixture(), preparation = new DocumentTextPreparation(fixture.client), measurer = preparation.measurer(base)
  const declared = '16px Fixture', resolved = '16px OfficeFixture'
  try {
    await preparation.layout(() => undefined, base, { ...context, fonts: { find: () => undefined, resolveFont: () => resolved } })
    assert.equal(measurer.font(declared), resolved)
    preparation.clear()
    assert.equal(measurer.font(declared), declared)
  } finally { preparation.dispose() }
})

test('shape packing keeps font ownership while recording context and font materialization', async () => {
  const font = { asset: { id: 'font', sha256: 'fixture-font', language: 'ar', features: ['kern=1'] }, bytes: new Uint8Array([0, 1, 2, 3]) }
  let packed, metrics
  const client = { submit(task, options) {
    packed = structuredClone(task, { transfer: [task.text.buffer, task.segments.buffer, task.fontBytes.buffer] })
    assert.equal(options.ownership, 'transfer')
    return { promise: Promise.resolve({ ...context, requestId: 'shape-packing', type: 'result', output: { kind: 'documentShaping',
      missingGlyphs: 1, missingOutlines: 0 }, metrics: { boundary: { inputCopies: 3 }, transport: { inputTransfers: 3 } } }) }
  } }
  const preparation = new DocumentTextPreparation(client)
  try {
    await preparation.layout(measurer => measurer.shape('😀', '16px Fixture', 'rtl', { before: 'A', after: 'ב' }), base,
      { ...context, fonts: { find: () => font, resolveFont: value => value }, onMetrics: value => { metrics = value } })
    assert.deepEqual([...packed.text], [65, 0xD83D, 0xDE00, 0x05D1])
    assert.deepEqual([...packed.segments], [1, 2, 1]); assert.deepEqual([...packed.fontBytes], [0, 1, 2, 3])
    assert.deepEqual([...font.bytes], [0, 1, 2, 3]); assert.notEqual(packed.fontBytes.buffer, font.bytes.buffer)
    assert.deepEqual(metrics.preparation, { inputCopies: 3, inputBytes: 8 + 12 + 4, outputCopies: 0, outputBytes: 0 })
    assert.equal(packed.params.language, 'ar'); assert.deepEqual(packed.params.features, ['kern=1'])
  } finally { preparation.dispose() }
})

test('same-face runs share one transferable input and keep unsupported glyph fallback local to its run', async () => {
  const font = { asset: { id: 'font', sha256: 'fixture-font' }, bytes: new Uint8Array([0, 1, 2, 3]) }
  const submissions = [], metrics = []
  const client = { submit(task) {
    const owned = structuredClone(task, { transfer: [task.text.buffer, task.segments.buffer, task.fontBytes.buffer] })
    submissions.push(owned)
    return { promise: Promise.resolve({ ...context, type: 'result', output: { kind: 'documentShaping',
      glyphCount: 2, pathCount: 1, missingGlyphs: 1, missingOutlines: 0,
      glyphs: new Uint32Array([3, 1, 2, 0, 0, 0, 5, 6, 1, 0]),
      positions: new Float64Array([8, 0, 0, 0, 8, 0, 0, 0]), pathOffsets: new Uint32Array([0, 1]),
      pathCommands: new Uint8Array([0]), pathCoordinates: new Float64Array(6), ascender: 10, descender: 3 },
      metrics: { boundary: { inputCopies: 3 } } }) }
  } }
  const preparation = new DocumentTextPreparation(client)
  try {
    const output = await preparation.layout(measurer => [
      measurer.shape('A', '16px Fixture', 'ltr', { before: 'X', after: 'Z' }),
      measurer.shape('B', '16px Fixture', 'rtl', { before: 'M', after: '' }),
    ], base, { ...context, fonts: { find: () => font }, onMetrics: value => metrics.push(value.preparation) })
    assert.equal(submissions.length, 1)
    const task = submissions[0]
    assert.deepEqual([...task.text], [88, 65, 90, 0, 77, 66])
    assert.deepEqual([...task.segments], [1, 1, 0, 0, 3, 5, 1, 1, 4, 6])
    assert.equal(task.params.isolatedContexts, true)
    assert.equal(output[0].width, 8); assert.equal(output[0].clusters[0].start, 0)
    assert.equal(output[1], undefined)
    assert.equal(font.bytes.byteLength, 4)
    assert.deepEqual(metrics, [{ inputCopies: 3, inputBytes: 56, outputCopies: 0, outputBytes: 0 }])
  } finally { preparation.dispose() }
})
