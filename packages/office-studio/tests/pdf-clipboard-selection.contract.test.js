import { effectScope, shallowRef } from 'vue'
import { expect, it, vi } from 'vitest'
import { usePdfClipboard } from '../src/components/pdf/use-pdf-clipboard.ts'

it.each(['unchanged', 'new-selection', 'new-paste', 'disposed'])(
  'pasting an image only selects the result while the initiating selection still owns it: %s', async reason => {
    const scope = effectScope(), selection = shallowRef({ id: 'first' })
    let resolveImage, revision = 0
    const pdf = {
      getRevision: () => revision,
      addImage: vi.fn(() => new Promise(resolve => { resolveImage = resolve })),
      addContentObject: () => { revision++; return 'text' },
    }
    const studio = { currentUserId: 'user' }, page = { id: 'page' }, select = vi.fn(), report = vi.fn()
    const clipboard = scope.run(() => usePdfClipboard({
      pdf: () => pdf, studio: () => studio, page: () => page, selection: () => selection.value,
      editable: () => true, visible: () => true, browser: () => undefined,
      canPaste: () => true, canCopy: () => false, canCut: () => false, select, removed: vi.fn(), report,
    }))
    try {
      const pending = clipboard.paste([.5, .5], { text: '', html: '', image: new Blob() })
      expect(pdf.addImage).toHaveBeenCalledOnce()
      if (reason === 'new-selection') selection.value = { id: 'other' }
      if (reason === 'new-paste') await clipboard.paste([.5, .5], { text: 'text', html: '' })
      if (reason === 'disposed') scope.stop()
      // Simulate a native request completing, even if it ignored cancellation.
      revision++
      resolveImage('image')
      await pending
      expect(select.mock.calls).toEqual(reason === 'unchanged' ? [['image']] : reason === 'new-paste' ? [['text']] : [])
      expect(report).not.toHaveBeenCalled()
    } finally { scope.stop() }
  },
)

function clipboardFixture(scope, studio = { currentUserId: 'alice' }, browser) {
  const selection = shallowRef({ id: 'rect', kind: 'rectangle', bounds: [.2, .3, .5, .7] })
  const page = shallowRef({ id: 'source-page', width: 600, height: 800, rotation: 0 })
  const pdf = {
    getRevision: () => 1, getId: () => 'pdf-' + page.value.id,
    copyContentObject: vi.fn(async () => ({ object: selection.value })),
    removeContentObject: vi.fn(() => { selection.value = undefined; return true }),
    pasteContentObject: vi.fn(async () => 'pasted'), addContentObject: vi.fn(() => 'plain'),
  }
  const sourceAllowed = vi.fn(() => true), report = vi.fn(), select = vi.fn()
  const clipboard = scope.run(() => usePdfClipboard({
    pdf: () => pdf, studio: () => studio, page: () => page.value, selection: () => selection.value,
    editable: () => true, visible: () => true, browser: () => browser, sourceAllowed,
    canPaste: () => true, canCopy: () => true, canCut: () => true, select, removed: vi.fn(), report,
  }))
  return { pdf, page, studio, selection, clipboard, select, report, sourceAllowed }
}

it('shares an authorized snapshot across PDF views, scales physical dimensions, and counts successful pastes only', async () => {
  const scope = effectScope()
  try {
    const source = clipboardFixture(scope), target = clipboardFixture(scope, source.studio)
    target.page.value = { id: 'landscape', width: 400, height: 1000, rotation: 90 }
    await source.clipboard.copy(true)
    expect(source.selection.value).toBeUndefined()
    expect(target.clipboard.hasLocalOnly()).toBe(true)
    target.pdf.pasteContentObject.mockResolvedValueOnce(null)
    for (let i = 0; i < 3; i++) await target.clipboard.paste([.5, .5])
    const frames = target.pdf.pasteContentObject.mock.calls.map(([, data]) => data.object.bounds)
    expect(frames).toEqual([[.1275, .61875, .3075, 1.41875], [.1275, .61875, .3075, 1.41875], [.135, .6375, .315, 1.4375]])
    expect(target.select).toHaveBeenCalledTimes(2)
    await target.clipboard.paste([.5, .5], undefined, true)
    expect(target.pdf.pasteContentObject.mock.calls[3][1].object.bounds[0]).toBeCloseTo(.41)
    expect(target.report).not.toHaveBeenCalled()
  } finally { scope.stop() }
})

it('a refused or locked cut retains the existing object and counter; an external paste supersedes it', async () => {
  const scope = effectScope()
  try {
    const { selection, pdf, clipboard } = clipboardFixture(scope)
    await clipboard.copy()
    await clipboard.paste([.5, .5])
    selection.value = { ...selection.value, id: 'other', kind: 'ellipse', locked: true }
    await clipboard.copy(true)
    expect(pdf.removeContentObject).not.toHaveBeenCalled()
    selection.value = { ...selection.value, locked: false }
    pdf.removeContentObject.mockReturnValueOnce(false)
    await clipboard.copy(true)
    await clipboard.paste([.5, .5])
    expect(pdf.pasteContentObject.mock.calls[1][1].object).toMatchObject({ kind: 'rectangle', bounds: [.225, .31875, .525, .71875] })
    await clipboard.paste([.25, .25], { text: 'external', html: '' })
    expect(pdf.addContentObject.mock.calls[0][1].text).toBe('external')
    expect(clipboard.hasLocalOnly()).toBe(false)
  } finally { scope.stop() }
})

it.each(['principal', 'permission', 'clear'])('invalidating the %s cancels pending session image work', async reason => {
  const scope = effectScope()
  try {
    const { pdf, studio, clipboard, sourceAllowed, select } = clipboardFixture(scope)
    let finish
    pdf.pasteContentObject.mockImplementation(() => new Promise(resolve => { finish = resolve }))
    await clipboard.copy()
    const pending = clipboard.paste([.5, .5])
    const signal = pdf.pasteContentObject.mock.calls[0][2].signal
    if (reason === 'principal') studio.currentUserId = 'bob'
    if (reason === 'permission') sourceAllowed.mockReturnValue(false)
    if (reason === 'clear') clipboard.clear()
    expect(clipboard.hasLocalOnly()).toBe(false)
    expect(signal.aborted).toBe(true)
    finish('stale')
    await pending
    expect(select).not.toHaveBeenCalled()
  } finally { scope.stop() }
})

it('system write denial still permits a session paste and a late copy cannot replace the last good snapshot', async () => {
  const scope = effectScope()
  vi.stubGlobal('ClipboardItem', class {})
  try {
    const write = vi.fn(async () => { throw new Error('denied') })
    const { pdf, clipboard, selection, report } = clipboardFixture(scope, undefined, { navigator: { clipboard: { write } } })
    await clipboard.copy()
    expect(write).toHaveBeenCalledOnce()
    expect(clipboard.hasLocalOnly()).toBe(true)
    let resume
    pdf.copyContentObject.mockImplementationOnce(() => new Promise(resolve => { resume = resolve }))
    const delayed = clipboard.copy()
    selection.value = { ...selection.value, id: 'changed', kind: 'ellipse' }
    resume({ object: selection.value })
    await delayed
    await clipboard.paste([.5, .5])
    expect(pdf.pasteContentObject.mock.calls[0][1].object.kind).toBe('rectangle')
    expect(report).not.toHaveBeenCalled()
  } finally { scope.stop(); vi.unstubAllGlobals() }
})
