import assert from 'node:assert/strict'
import { afterAll, test } from 'vitest'
import { createServer } from 'vite'

const vite = await createServer({ configFile: './vite.config.ts', server: { middlewareMode: true, hmr: false }, appType: 'custom' })
const { validateTask, cloneTask, taskViews } = await vite.ssrLoadModule('/packages/office-studio/src/compute/tasks.ts')
const { estimateDrawingMLEffectMemory, readDrawingMLEffectOutput } = await vite.ssrLoadModule('/packages/office-studio/src/compute/drawingml-effect-tasks.ts')
const { calculateDrawingMLEffects } = await vite.ssrLoadModule('/packages/office-studio/src/compute/drawingml-effect.worker.ts')
const { createWasmTaskControl } = await vite.ssrLoadModule('/packages/office-studio/src/platform/wasm/task-protocol.ts')
afterAll(() => vite.close())

function task() {
  return { kind: 'drawingmlEffects', layers: Uint8Array.from([255,0,0,255, 0,255,0,255]), params: {
    schemaVersion: 1, width: 2, height: 1, shapeWidth: 2, shapeHeight: 1, originX: 0, originY: 0, ratioX: 1, ratioY: 1,
    layerCount: 1, sources: { owner: 0 }, fills: {}, graph: { kind: 'cont', attributes: { type: 'tree' }, children: [{ kind: 'alphaModFix', attributes: { amt: 0.5 } }] },
  } }
}

test('effect tasks validate shared graph bounds, independent layer storage and explicit working admission', () => {
  const input = task()
  const memory = estimateDrawingMLEffectMemory(input.params)
  validateTask(input, memory.estimatedPeakBytes)
  assert.throws(() => validateTask(input, memory.estimatedPeakBytes - 1), /COMPUTE_MEMORY_LIMIT|内存/)
  const detached = cloneTask(input)
  detached.layers[0] = 0
  detached.params.graph.children[0].attributes.amt = 0.25
  assert.equal(input.layers[0], 255)
  assert.equal(input.params.graph.children[0].attributes.amt, 0.5)
  assert.deepEqual(taskViews(input), [input.layers])
  assert.throws(() => validateTask({ ...input, params: { ...input.params, width: 16385 } }), /无效/)
  const cycle = task(); cycle.params.graph.attributes.name = 'loop'; cycle.params.graph.children = [{ kind: 'effect', attributes: { ref: 'loop' } }]
  assert.throws(() => validateTask(cycle), /环/)
})

test('effect result guard rejects a stale engine, mismatched dimensions and aliased native memory', async () => {
  const input = task(), context = createWasmTaskControl('drawingmlEffects', 'effect-1', 'doc-1', 4)
  assert.equal(readDrawingMLEffectOutput({ kind: input.kind, engineVersion: 'old', width: 2, height: 1, pixels: new Uint8Array(8) }, input.params), null)
  let freedStepper = 0, freedResult = 0
  const memory = new WebAssembly.Memory({ initial: 1 })
  const loaded = { memory, module: { compute_yield: async () => {}, create_drawingml_effects: () => ({
    step: () => true, progress: () => 1, free: () => freedStepper++, finish: () => ({ free: () => freedResult++,
      copy_pixels: () => new Uint8Array(memory.buffer, 0, 8), metadata: () => ({ context, engineVersion: 'drawingml-effects-1', width: 2, height: 1, byteLength: 8 }) }),
  }) } }
  await assert.rejects(calculateDrawingMLEffects(loaded, input, context, () => {}, () => {}), /WASM|memory|内存|独立/)
  assert.equal(freedResult, 1)
  assert.equal(freedStepper, 1)
})

test('effect cancellation after a real scheduler yield releases the retained kernel before finish', async () => {
  const input = task(), context = createWasmTaskControl('drawingmlEffects', 'effect-2', 'doc-1', 5)
  input.params.sourceTransform = 'signatureWhiteRemoval'
  let aborted = false, freed = 0, finished = 0, steps = 0
  const loaded = { memory: new WebAssembly.Memory({ initial: 1 }), module: {
    compute_yield: async () => { aborted = true }, create_drawingml_effects: () => ({
      step: () => { steps++; return false }, progress: () => 0.25, finish: () => { finished++; throw new Error('must not finish cancelled pixels') }, free: () => freed++,
    }),
  } }
  await assert.rejects(calculateDrawingMLEffects(loaded, input, context, () => { if (aborted) throw new Error('cancelled') }, () => {}), /cancelled/)
  assert.equal(steps, 1); assert.equal(finished, 0); assert.equal(freed, 1)
})

test('signature preparation is explicit in both task and result, and never silently falls back to unchanged pixels', () => {
  const input = task(); input.params.sourceTransform = 'signatureWhiteRemoval'
  validateTask(input)
  assert.equal(cloneTask(input).params.sourceTransform, 'signatureWhiteRemoval')
  assert.throws(() => validateTask({ ...input, params: { ...input.params, sourceTransform: 'unknown' } }), /无效/)
  const output = { kind: input.kind, engineVersion: 'drawingml-effects-1', width: 2, height: 1, pixels: new Uint8Array(8) }
  assert.equal(readDrawingMLEffectOutput(output, input.params), null)
  const normalized = readDrawingMLEffectOutput({ ...output, sourceTransform: 'signatureWhiteRemoval' }, input.params)
  assert.equal(normalized?.sourceTransform, 'signatureWhiteRemoval')
  // The Worker normalizes before transfer; the client must accept that exact normalized DTO.
  assert.deepEqual(readDrawingMLEffectOutput(normalized, input.params), normalized)
  assert.equal(normalized.pixels, output.pixels)
  assert.equal(readDrawingMLEffectOutput({ ...output, sourceTransform: 'signatureWhiteRemoval' }, task().params), null)
})
