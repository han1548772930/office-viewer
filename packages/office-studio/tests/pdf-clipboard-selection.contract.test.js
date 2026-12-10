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
