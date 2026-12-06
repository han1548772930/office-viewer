import assert from 'node:assert/strict'
import { test } from 'vitest'
import { createBlankWorkbook } from '../src/domain/model.ts'
import { officeSignatureMatchesNativeModel, sumOfficeSignatureMetrics } from '../src/features/signatures/office-signature-projection.ts'

const metrics = { elapsedMs: 2, boundary: { inputCopies: 1, inputBytes: 8, outputCopies: 1, outputBytes: 4,
  rustBufferClones: 0, controlDtoConversions: 1, jsonConversions: 0 }, transport: { inputTransfers: 1, inputBytes: 8,
  outputTransfers: 1, outputBytes: 4, structuredResultMessages: 1 } }

// Adapter drafts exercise native-projection admission independently from ZIP
// parsing. Real Office fixtures are required in the batch acceptance phase.
function fixture() {
  const model = createBlankWorkbook(); model.id = 'projection'
  const native = structuredClone(model)
  native.sheets[0].id = 'projection-sheet-0'
  native.sheets[0].metadata = { nativeAuthorSource: '<worksheet/>' }
  const state = { warnings: [], parsed: native, write: 0, parse: 0, disposed: 0 }
  const studio = {
    createWriterClient() { return { async exportModel(kind, author, options) {
      state.write++; assert.equal(kind, 'workbook'); assert.equal(author.nativeSignature, undefined)
      assert.equal(options.format, 'xlsx'); options.isCurrent()
      return { bytes: new Uint8Array([1, 2, 3, 4]), warnings: state.warnings, metrics }
    }, dispose() { state.disposed++ } } },
    createParserClient() { return { async parse(file, options) {
      state.parse++; assert.equal((await file.arrayBuffer()).byteLength, 4); assert.equal(options.unitId, model.id)
      options.isCurrent()
      return { format: 'xlsx', kind: 'workbook', model: state.parsed, task: { metrics } }
    }, dispose() { state.disposed++ } } },
  }
  return { studio, model, native, state }
}

test('new model compares actual native projection and retains real sequential metrics', async () => {
  const { studio, model, native, state } = fixture(); let aggregate
  assert.equal(await officeSignatureMatchesNativeModel(studio, model, native, 'xlsx', {}, () => {},
    value => { aggregate = sumOfficeSignatureMetrics(aggregate, value) }), true)
  assert.deepEqual([state.write, state.parse, state.disposed], [1, 1, 2])
  assert.equal(aggregate.boundary.inputBytes, 16); assert.equal(aggregate.transport.outputBytes, 8)
})

test('native provenance is compared instead of being discarded', async () => {
  const { studio, model, native, state } = fixture()
  state.parsed = structuredClone(native); state.parsed.sheets[0].metadata.nativeAuthorSource = '<worksheet changed="true"/>'
  assert.equal(await officeSignatureMatchesNativeModel(studio, model, native, 'xlsx', {}, () => {}), false)
})

test('writer fidelity diagnostics reject signing and release the writer', async () => {
  const { studio, model, native, state } = fixture(); state.warnings = [{ code: 'LOSS', message: 'missing author source' }]
  await assert.rejects(() => officeSignatureMatchesNativeModel(studio, model, native, 'xlsx', {}, () => {}),
    error => error.code === 'SIGNATURE_PROJECTION_LOSS')
  assert.deepEqual([state.write, state.parse, state.disposed], [1, 0, 1])
})

test('identical parsed author data and XLSB originals never invoke a projection writer', async () => {
  const { studio, native, model, state } = fixture()
  assert.equal(await officeSignatureMatchesNativeModel(studio, native, native, 'xlsx', {}, () => {}), true)
  assert.equal(await officeSignatureMatchesNativeModel(studio, model, native, 'xlsb', {}, () => {}), false)
  assert.deepEqual([state.write, state.parse], [0, 0])
})
