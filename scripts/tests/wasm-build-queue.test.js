import assert from 'node:assert/strict'
import test from 'node:test'
import { runWasmBuildQueue } from '../wasm-build-queue.js'

function deferred() {
  let resolve
  let reject
  const promise = new Promise((yes, no) => { resolve = yes; reject = no })
  return { promise, resolve, reject }
}

test('keeps at most two builds active and fills each available slot', async () => {
  const builds = Array.from({ length: 5 }, deferred)
  const started = []
  let active = 0
  let peak = 0
  const result = runWasmBuildQueue([0, 1, 2, 3, 4], async index => {
    started.push(index)
    peak = Math.max(peak, ++active)
    const code = await builds[index].promise
    active--
    return code
  })
  assert.deepEqual(started, [0, 1])
  builds[1].resolve(0)
  await builds[1].promise
  await Promise.resolve()
  assert.deepEqual(started, [0, 1, 2])
  for (const build of builds) build.resolve(0)
  assert.equal(await result, 0)
  assert.deepEqual(started, [0, 1, 2, 3, 4])
  assert.equal(peak, 2)
  assert.equal(active, 0)
})

test('stops queued builds after failure and waits for the other active build', async () => {
  const first = deferred()
  const second = deferred()
  const started = []
  let finished = false
  const result = runWasmBuildQueue([0, 1, 2, 3], index => {
    started.push(index)
    return index === 0 ? first.promise : second.promise
  }).then(code => { finished = true; return code })
  first.resolve(7)
  await first.promise
  await Promise.resolve()
  assert.deepEqual(started, [0, 1])
  assert.equal(finished, false)
  second.resolve(0)
  assert.equal(await result, 7)
  assert.deepEqual(started, [0, 1])
})

test('drains active builds before propagating a launch error', async () => {
  const first = deferred()
  const second = deferred()
  const error = new Error('spawn failed')
  const started = []
  const result = runWasmBuildQueue([0, 1, 2], index => {
    started.push(index)
    return index === 0 ? first.promise : second.promise
  })
  first.reject(error)
  await Promise.resolve()
  second.resolve(0)
  await assert.rejects(result, value => value === error)
  assert.deepEqual(started, [0, 1])
})

test('single-job builds wait for the previous module and stop on its failure', async () => {
  const first = deferred()
  const started = []
  const result = runWasmBuildQueue([0, 1, 2], index => {
    started.push(index)
    return index === 0 ? first.promise : 7
  }, { serial: true })
  assert.deepEqual(started, [0])
  first.resolve(0)
  assert.equal(await result, 7)
  assert.deepEqual(started, [0, 1])
})

test('an empty queue starts no processes', async () => {
  assert.equal(await runWasmBuildQueue([], () => { throw new Error('unexpected build') }), 0)
})
