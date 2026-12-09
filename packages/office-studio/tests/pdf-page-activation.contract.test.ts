import { describe, expect, it } from 'vitest'
import { createPdfPageActivation } from '../src/components/pdf/pdf-page-activation.ts'

function deferred() {
  let resolve!: (value: boolean) => void
  const promise = new Promise<boolean>(accept => { resolve = accept })
  return { promise, resolve }
}

describe('PDF visible page gesture activation', () => {
  it('starts on the target page only after its input owners have switched', async () => {
    const gate = createPdfPageActivation(), ready = deferred(), calls: string[] = []
    const pending = gate.begin(1, () => ready.promise, () => calls.push('draw on target'))
    expect(calls).toEqual([])
    ready.resolve(true)
    await pending
    expect(calls).toEqual(['draw on target'])
  })

  it('does not resurrect a released, canceled, superseded or rejected gesture', async () => {
    const gate = createPdfPageActivation(), calls: number[] = []
    const first = deferred(), second = deferred(), third = deferred()
    const a = gate.begin(1, () => first.promise, () => calls.push(1))
    gate.end(1)
    first.resolve(true)
    await a
    const b = gate.begin(2, () => second.promise, () => calls.push(2))
    const c = gate.begin(3, () => third.promise, () => calls.push(3))
    second.resolve(true)
    third.resolve(false)
    await Promise.all([b, c])
    const fourth = deferred()
    const d = gate.begin(4, () => fourth.promise, () => calls.push(4))
    gate.cancel()
    fourth.resolve(true)
    await d
    expect(calls).toEqual([])
  })
})
