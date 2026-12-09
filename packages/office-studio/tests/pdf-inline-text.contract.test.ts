import { effectScope, nextTick, ref, shallowRef } from 'vue'
import { describe, expect, it, vi } from 'vitest'
import type { FPdf, PdfContentObject } from '../src/api/pdf-facade.ts'
import type { OfficeStudio } from '../src/api/office-studio.ts'
import type { PdfContentRecordLayout } from '../src/features/pdf/pdf-native-client.ts'
import type { PdfStructuredContent } from '../src/features/pdf/pdf-structured-content.ts'
import { normalizeContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import { usePdfInlineText } from '../src/components/pdf/use-pdf-inline-text.ts'

function fixture() {
  const body = { kind: 'paragraph' as const, blocks: [{ id: 'first', text: 'BeforeAfter', textStyle: { bold: true } }] }
  const object = shallowRef<PdfContentObject>({ ...normalizeContentObject({ kind: 'paragraph', bounds: [.1, .1, .7, .5], body }), id: 'object', basisRotation: 0 })
  const revision = ref(0), pageId = ref('p1'), allowed = ref(true), selected = ref('object'), locked = ref(false)
  let accept = true
  const patches: unknown[] = [], errors: unknown[] = []
  const requests: { body: PdfStructuredContent; signal: AbortSignal; resolve: (records: readonly PdfContentRecordLayout[]) => void }[] = []
  const pdf = { can: () => allowed.value, getId: () => 'pdf', getRevision: () => revision.value,
    getPageById: () => ({ getGeometry: () => ({ width: 600, height: 800, rotation: 0 }) }),
    getContentLayout: (_page: string, _id: string, options: { signal: AbortSignal; body?: PdfStructuredContent }) =>
      new Promise<readonly PdfContentRecordLayout[]>(resolve => requests.push({ body: options.body ?? object.value.body!, signal: options.signal, resolve })),
    updateContentObject: (_page: string, _id: string, patch: Partial<PdfContentObject>) => {
      if (!accept) return false
      patches.push(patch); object.value = { ...object.value, ...patch }; revision.value++; return true
    },
  } as unknown as FPdf
  const studio = { isDisposed: false, currentUserId: 'author', getCommandDisabledReasons: () => locked.value ? [{ id: 'locked' }] : [] } as unknown as OfficeStudio
  const scope = effectScope()
  const editor = scope.run(() => usePdfInlineText({ pdf: () => pdf, studio: () => studio, pageId: () => pageId.value,
    revision: () => revision.value, selectedId: () => selected.value, allowed: () => allowed.value, focus: () => {}, report: e => errors.push(e) }))!
  function resolve(index = requests.length - 1) {
    const request = requests[index]!, body = request.body
    const records = body.kind === 'paragraph' ? body.blocks : body.kind === 'table' ? body.cells : body.items
    request.resolve(records.map((record, index) => ({ id: record.id, bounds: [0, index / records.length, 1, (index + 1) / records.length] })))
  }
  return { editor, scope, object, revision, pageId, selected, allowed, locked, requests, resolve, patches, errors, deny: () => { accept = false } }
}

describe('PDF native record input sessions', () => {
  it('retains a draft and IME result through a temporary command lock and commits once after release', async () => {
    const h = fixture()
    try {
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.change('Retained'); h.editor.composition(true)
      h.locked.value = true; await nextTick()
      expect(h.editor.locked.value).toBe(true)
      expect(h.editor.commit()).toBe(false)
      h.editor.change('Retained中文'); h.editor.composition(false)
      expect(h.editor.commit()).toBe(false)
      expect(h.editor.draft.value?.value).toBe('Retained中文')
      expect(h.patches).toHaveLength(0)
      h.locked.value = false; await nextTick()
      expect(h.editor.commit()).toBe(true)
      expect(h.object.value.body).toMatchObject({ blocks: [{ text: 'Retained中文' }] })
      expect(h.patches).toHaveLength(1)
    } finally { h.scope.stop() }
  })

  it('joins split paragraphs at Backspace boundaries without publishing intermediate history', async () => {
    const h = fixture()
    try {
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.split(6, 6); h.resolve(); await nextTick()
      h.editor.change('Second')
      h.editor.composition(true)
      const requests = h.requests.length
      h.editor.deleteBoundary('backward', 0)
      expect(h.requests).toHaveLength(requests)
      h.editor.composition(false)
      h.editor.deleteBoundary('backward', 0)
      expect(h.editor.commit()).toBe(false)
      h.resolve(); await nextTick()
      expect(h.editor.draft.value).toMatchObject({ value: 'BeforeSecond', recordId: 'first', caret: 6 })
      expect(h.patches).toHaveLength(0)
      expect(h.editor.commit()).toBe(true)
      expect(h.patches).toHaveLength(1)
      expect(h.object.value.body).toMatchObject({ blocks: [{ id: 'first', text: 'BeforeSecond', textStyle: { bold: true } }] })
    } finally { h.scope.stop() }
  })
  it('merges different local styles into retained runs and publishes only the accepted draft', async () => {
    const h = fixture()
    try {
      h.object.value = { ...h.object.value, body: { kind: 'paragraph', blocks: [
        { id: 'first', text: 'Bold', textStyle: { bold: true } }, { id: 'second', text: 'Italic', textStyle: { italic: true } },
      ] } }
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.deleteBoundary('forward', 4)
      h.resolve(); await nextTick()
      expect(h.errors).toHaveLength(0)
      expect(h.editor.draft.value?.value).toBe('BoldItalic')
      expect(h.editor.draft.value?.body).toMatchObject({ blocks: [{ id: 'first', textRuns: [
        { start: 0, end: 4, textStyle: { bold: true } }, { start: 4, end: 10, textStyle: { italic: true } },
      ] }] })
      expect(h.patches).toHaveLength(0)
      h.editor.change('BoldItalic!')
      expect(h.editor.commit()).toBe(true)
      expect(h.patches).toHaveLength(1)
      expect(h.object.value.body).toMatchObject({ blocks: [{ text: 'BoldItalic!', textRuns: [
        { start: 0, end: 4, textStyle: { bold: true } }, { start: 4, end: 11, textStyle: { italic: true } },
      ] }] })
    } finally { h.scope.stop() }
  })
  it('coalesces typing layout, rejects stale results, and leaves input and commit available', async () => {
    vi.useFakeTimers()
    const h = fixture()
    try {
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.change('One'); h.editor.change('Two')
      expect(h.editor.layoutCurrent.value).toBe(false)
      await vi.advanceTimersByTimeAsync(100)
      expect(h.requests).toHaveLength(2)
      expect(h.editor.busy.value).toBe(false)
      const pending = h.requests[1]!
      h.editor.change('Latest')
      expect(pending.signal.aborted).toBe(true)
      h.resolve(1); await nextTick()
      expect(h.editor.draft.value?.value).toBe('Latest')
      expect(h.editor.layoutCurrent.value).toBe(false)
      await vi.advanceTimersByTimeAsync(100)
      h.requests[2]!.resolve([{ id: 'first', bounds: [0, 0, 1, .3], textBounds: [0, .1, 1, .3] }]); await nextTick()
      expect(h.editor.textBounds.value).toEqual([0, .1, 1, .3])
      expect(h.editor.layoutCurrent.value).toBe(true)
      expect(h.editor.layout.value?.id).toBe('first')
      expect(h.editor.commit()).toBe(true)
      expect(h.patches).toHaveLength(1)
    } finally { h.scope.stop(); vi.useRealTimers() }
  })
  it('exits an empty root list in place and keeps ordinary paragraph Tab text in the same transaction', async () => {
    const h = fixture()
    try {
      h.object.value = { ...normalizeContentObject({ kind: 'list', bounds: [.1, .1, .7, .5],
        body: { kind: 'list', listKind: 'ordered', items: [{ id: 'empty', text: '', level: 0 }] } }), id: 'object', basisRotation: 0 }
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.split(0, 0); h.resolve(); await nextTick()
      expect(h.editor.draft.value?.body).toMatchObject({ items: [{ id: 'empty', paragraph: true, level: 0 }] })
      h.editor.navigate('forward', 0); h.resolve(); await nextTick()
      expect(h.editor.draft.value?.value).toBe('\t')
      expect(h.editor.draft.value?.recordId).toBe('empty')
      expect(h.patches).toHaveLength(0)
      expect(h.editor.commit()).toBe(true)
      expect(h.patches).toHaveLength(1)
    } finally { h.scope.stop() }
  })
  it('ends a reverted draft without creating history or blocking the next tool', async () => {
    const h = fixture()
    try {
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.change('Changed'); h.editor.change('BeforeAfter'); h.deny()
      expect(h.editor.commit()).toBe(true)
      expect(h.patches).toHaveLength(0)
      expect(h.editor.draft.value).toBeUndefined()
    } finally { h.scope.stop() }
  })
  it('inserts a Tab at the text selection instead of navigating to another paragraph', async () => {
    const h = fixture()
    try {
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.navigate('forward', 6, 6); h.resolve(); await nextTick()
      expect(h.editor.draft.value?.value).toBe('Before\tAfter')
      expect(h.editor.draft.value?.caret).toBe(7)
      expect(h.editor.draft.value?.recordId).toBe('first')
    } finally { h.scope.stop() }
  })
  it('opens an empty paragraph without publishing a record until the user changes it', async () => {
    const h = fixture()
    try {
      h.object.value = { ...h.object.value, body: { kind: 'paragraph', blocks: [] } }
      const opening = h.editor.start(h.object.value); h.resolve(); expect(await opening).toBe(true)
      expect(h.editor.draft.value?.value).toBe('')
      expect(h.editor.commit()).toBe(true)
      expect(h.patches).toHaveLength(0)
      const second = h.editor.start(h.object.value); h.resolve(); await second
      h.editor.change('New paragraph'); expect(h.editor.commit()).toBe(true)
      expect(h.object.value.body).toMatchObject({ blocks: [{ text: 'New paragraph' }] })
      expect(h.patches).toHaveLength(1)
    } finally { h.scope.stop() }
  })
  it('splits retained formatting in a draft, blocks IME publication and commits one transaction', async () => {
    const h = fixture()
    try {
      const opening = h.editor.start(h.object.value); h.resolve(); expect(await opening).toBe(true)
      h.editor.split(6, 6)
      expect(h.editor.commit()).toBe(false)
      expect(h.requests.at(-1)!.signal.aborted).toBe(false)
      h.resolve(); await nextTick()
      expect(h.editor.draft.value?.value).toBe('After')
      expect(h.patches).toHaveLength(0)
      h.editor.change('中文')
      h.editor.composition(true)
      expect(h.editor.commit()).toBe(false)
      h.editor.composition(false)
      expect(h.editor.commit()).toBe(true)
      expect(h.patches).toHaveLength(1)
      expect(h.object.value.body).toMatchObject({ blocks: [{ text: 'Before', textStyle: { bold: true } }, { text: '中文', textStyle: { bold: true } }] })
    } finally { h.scope.stop() }
  })
  it('keeps a rejected draft and discards stale layout after page changes or disposal', async () => {
    const h = fixture()
    const opening = h.editor.start(h.object.value); h.resolve(); await opening
    h.editor.change('Retained'); h.deny()
    expect(h.editor.commit()).toBe(false)
    expect(h.editor.draft.value?.value).toBe('Retained')
    h.editor.split(3, 3)
    const request = h.requests.at(-1)!
    h.pageId.value = 'p2'; await nextTick()
    expect(request.signal.aborted).toBe(true)
    h.resolve(); await nextTick()
    expect(h.editor.draft.value).toBeUndefined()
    const late = h.editor.start(h.object.value)
    h.scope.stop(); h.resolve()
    expect(await late).toBe(false)
    expect(h.patches).toHaveLength(0)
  })
})
