import { effectScope, nextTick, ref, shallowRef } from 'vue'
import { describe, expect, it } from 'vitest'
import type { FPdf } from '../src/api/pdf-facade.ts'
import type { OfficeStudio } from '../src/api/office-studio.ts'
import type { PdfPage } from '../src/features/pdf/pdf-page-plan.ts'
import type { PdfTextSpan } from '../src/features/pdf/pdf-native-client.ts'
import { usePdfPageText } from '../src/components/pdf/use-pdf-page-text.ts'

const pages: PdfPage[] = Array.from({ length: 3 }, (_, index) => ({ id: `p${index}`, sourceIndex: index, width: 600, height: 800, rotation: 0 }))
const span: PdfTextSpan = { id: 'span', text: 'AB', fontName: 'Helvetica', fontSize: 12, bold: false, italic: false,
  separatorBefore: '', rectangle: { x: .1, y: .1, width: .2, height: .1 }, glyphs: [
    { start: 0, end: 1, rectangle: { x: .1, y: .1, width: .1, height: .1 } },
    { start: 1, end: 2, rectangle: { x: .2, y: .1, width: .1, height: .1 } },
  ] }

function harness() {
  const revision = ref(0), allowed = ref(true), page = shallowRef(pages[0]!), visible = shallowRef(pages.slice(0, 2))
  const calls: { id: string; signal: AbortSignal; resolve: (spans: readonly PdfTextSpan[]) => void }[] = []
  const pdf = { can: () => allowed.value, getId: () => 'pdf', getRevision: () => revision.value,
    getPageText: (id: string, { signal }: { signal: AbortSignal }) => new Promise<readonly PdfTextSpan[]>(resolve => { calls.push({ id, signal, resolve }) }),
  } as unknown as FPdf
  const studio = { isDisposed: false, currentUserId: 'author', getCommandDisabledReasons: () => [] } as unknown as OfficeStudio
  const scope = effectScope()
  const text = scope.run(() => usePdfPageText({ pdf: () => pdf, studio: () => studio, page: () => page.value,
    visiblePages: () => visible.value, revision, permitted: () => allowed.value,
    queue: { run: work => work() }, focus: () => {}, report: reason => { throw reason },
  }))!
  return { scope, text, calls, page, visible, revision, allowed }
}

describe('PDF mounted page text ownership', () => {
  it('enables selection when an already observed empty layer finishes after a tool change', async () => {
    const h = harness()
    try {
      h.allowed.value = false
      expect(h.text.ready.value).toBe(false)
      h.allowed.value = true
      expect(h.text.ready.value).toBe(false)
      h.calls[0]!.resolve([span]); await nextTick()
      expect(h.text.ready.value).toBe(false)
      h.calls[2]!.resolve([span]); await nextTick()
      expect(h.text.ready.value).toBe(true)
      expect(h.text.selectAll()).toBe(true)
      expect(h.text.selectedText()).toBe('AB')
    } finally { h.scope.stop() }
  })

  it('uses the visible neighbor on its first gesture without extracting it again', async () => {
    const h = harness()
    try {
      h.calls.forEach(call => call.resolve([span]))
      await nextTick()
      expect(h.text.readyOnPage('p1')).toBe(true)
      h.page.value = pages[1]!
      expect(h.text.start({ x: .11, y: .15 }, false)).toBe(true)
      h.text.move({ x: .29, y: .15 })
      expect(h.text.selectedText()).toBe('AB')
      expect(h.calls.map(call => call.id)).toEqual(['p0', 'p1'])
    } finally { h.scope.stop() }
  })

  it('retains completed text for the unchanged neighbor while refreshing the revised page', async () => {
    const h = harness()
    try {
      const [active, neighbor] = h.calls
      active!.resolve([span]); neighbor!.resolve([span]); await nextTick()
      h.revision.value++
      expect(h.calls.map(call => call.id)).toEqual(['p0', 'p1'])
      h.page.value = { ...pages[0]!, contentObjects: [] }
      expect(h.calls.map(call => call.id)).toEqual(['p0', 'p1', 'p0'])
      expect(active!.signal.aborted).toBe(true)
      expect(neighbor!.signal.aborted).toBe(false)
      expect(h.text.ready.value).toBe(false)
      expect(h.text.readyOnPage('p1')).toBe(true)
      h.visible.value = [h.page.value, pages[1]!]
      h.calls[2]!.resolve([span]); await nextTick()
      expect(h.text.ready.value).toBe(true)
      expect(h.calls).toHaveLength(3)
      h.allowed.value = false
      expect(h.text.readyOnPage('p1')).toBe(false)
      expect(neighbor!.signal.aborted).toBe(true)
    } finally { h.scope.stop() }
  })

  it('evicts departed pages and rejects late results after revision, permission and disposal changes', async () => {
    const h = harness()
    const old = [...h.calls]
    h.visible.value = [pages[0]!, pages[2]!]
    expect(old[1]!.signal.aborted).toBe(true)
    h.revision.value++
    expect(old[0]!.signal.aborted).toBe(true)
    old.forEach(call => call.resolve([span]))
    await nextTick()
    expect(h.text.ready.value).toBe(false)
    expect(h.text.readyOnPage('p1')).toBe(false)
    h.allowed.value = false
    expect(h.calls.every(call => call.signal.aborted)).toBe(true)
    h.allowed.value = true
    const remaining = h.calls.filter(call => !call.signal.aborted)
    h.scope.stop()
    expect(remaining.every(call => call.signal.aborted)).toBe(true)
    remaining.forEach(call => call.resolve([span]))
    await nextTick()
    expect(h.text.readyOnPage('p0')).toBe(false)
  })
})
