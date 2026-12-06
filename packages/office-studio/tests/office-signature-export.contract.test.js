import assert from 'node:assert/strict'
import { test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { createBlankWorkbook } from '../src/domain/model.ts'
import { CalculationMode } from '../src/api/formula-public-contract.ts'
import { OFFICE_EXPORT_COMMANDS } from '../src/api/office-export-commands.ts'
import { officePackageBase64, officePackageSha256 } from '../src/features/signatures/office-signature-source.ts'
import { createWasmTaskControl } from '../src/platform/wasm/task-protocol.ts'

// Adapter/command boundary drafts. The synthetic bytes are deliberately not
// an Office fixture; native parsing and XMLDSIG acceptance have separate tests.
async function fixture(t, format = 'xlsx') {
  const bytes = new Uint8Array([80, 75, 1, 2, 3]), baseline = createBlankWorkbook()
  baseline.id = 'signed-export'; baseline.nativeSignature = { version: 1, format, packageBase64: officePackageBase64(bytes),
    packageSha256: await officePackageSha256(bytes), partNames: ['_xmlsignatures/sig1.xml'], graphErrors: [] }
  let model, writerCalls = 0, parseCalls = 0
  const state = { alter: undefined }
  const metrics = { elapsedMs: 1, boundary: { inputCopies: 1, inputBytes: bytes.length, outputCopies: 0, outputBytes: 0, rustBufferClones: 0, controlDtoConversions: 1, jsonConversions: 0 },
    transport: { inputTransfers: 1, inputBytes: bytes.length, outputTransfers: 0, outputBytes: 0, structuredResultMessages: 1 } }
  const studio = new OfficeStudio({ initialFormulaComputing: CalculationMode.NO_CALCULATION,
    writerFactory: () => ({ async exportModel(kind, author, options) {
      writerCalls++; assert.equal(author.nativeSignature, undefined)
      return { bytes: new Uint8Array([9]), warnings: [], metrics,
        context: createWasmTaskControl('export', 'projection-write', author.id, options.modelRevision ?? 0, options.budget) }
    }, dispose() {} }),
    parserFactory: () => ({ async parse(file, options) {
      parseCalls++; const projection = file.name.startsWith('signature-projection.')
      assert.deepEqual(new Uint8Array(await file.arrayBuffer()), projection ? new Uint8Array([9]) : bytes)
      const parsed = structuredClone(model); parsed.id = options.unitId
      if (!projection) state.alter?.(parsed)
      const context = createWasmTaskControl('parse', 'signed-source-parse', options.unitId, options.baseRevision ?? 0, options.budget)
      options.isCurrent?.(context)
      return { kind: 'workbook', model: parsed, format, fileName: file.name, size: file.size, parserVersion: 'contract', diagnostics: [], stats: {}, capabilities: [],
        task: { context, metrics } }
    }, dispose() {} }),
  })
  t.onTestFinished(() => studio.dispose())
  model = studio.createWorkbook(baseline, true)
  return { studio, model, bytes, state, counts: () => ({ writerCalls, parseCalls }) }
}

test('signed original bytes bypass rewriting and retain parser copy/transfer metrics', async t => {
  const { studio, model, bytes, counts } = await fixture(t)
  const result = await studio.executeCommand(OFFICE_EXPORT_COMMANDS.model, { model, options: { format: 'xlsx' } })
  assert.deepEqual(result.bytes, bytes); assert.notEqual(result.bytes.buffer, bytes.buffer)
  assert.deepEqual(counts(), { writerCalls: 0, parseCalls: 1 })
  assert.equal(result.metrics.boundary.inputBytes, bytes.length)
  assert.equal(result.sourcePreparation.parserCopyBytes, bytes.length)
  assert.equal(studio.editor.history.units[model.id]?.undo.length ?? 0, 0, 'saving signed bytes must not create author history')
})

test('claimed source digest and equal unit identity cannot conceal different author data', async t => {
  const { studio, model, state } = await fixture(t)
  state.alter = parsed => { parsed.sheets[0].name = 'different author sheet' }
  await assert.rejects(() => studio.executeCommand(OFFICE_EXPORT_COMMANDS.model, { model }), error => error.code === 'SIGNATURE_MODEL_MISMATCH')
})

test('XLSB signed originals save in their native format and require explicit signature removal for conversion', async t => {
  const { studio, model, bytes, counts } = await fixture(t, 'xlsb')
  await assert.rejects(() => studio.executeCommand(OFFICE_EXPORT_COMMANDS.model, { model, options: { format: 'xlsx' } }), error => error.code === 'SIGNATURE_FORMAT_CHANGE')
  assert.deepEqual((await studio.executeCommand(OFFICE_EXPORT_COMMANDS.model, { model, options: { format: 'xlsb' } })).bytes, bytes)
  assert.equal(counts().writerCalls, 0)
})

test('partial-sheet and online-attachment requests cannot silently preserve old signatures', async t => {
  const { studio, model, counts } = await fixture(t)
  for (const options of [{ sheetId: model.sheets[0].id }, { oleAttachmentSource: 'online' }])
    await assert.rejects(() => studio.executeCommand(OFFICE_EXPORT_COMMANDS.model, { model, options }), error => error.code === 'SIGNATURE_CONTENT_LOCKED')
  assert.deepEqual(counts(), { writerCalls: 0, parseCalls: 0 })
})
