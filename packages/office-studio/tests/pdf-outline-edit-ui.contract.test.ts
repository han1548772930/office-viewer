// UI task/feedback ownership; native file behavior is covered by deferred browser/Rust cases.
import { effectScope, nextTick, ref, shallowRef } from 'vue'
import { describe, expect, it, vi } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { PDF_COMMANDS, type FPdf, type PdfOutlineChange } from '../src/api/pdf-facade.ts'
import { usePdfOutlineEdit } from '../src/components/pdf/use-pdf-outline-edit.ts'
import type { PdfOutlineEntry } from '../src/features/pdf/pdf-native-client.ts'
import type { PdfRasterQueue } from '../src/components/pdf/pdf-raster-queue.ts'

function fixture() {
  const studio = new OfficeStudio({ currentUserId: 'outline-owner' }), scope = effectScope()
  const revision = ref(4), pageId = ref('paper'), enabled = ref(true), state = { actual: 4, changed: true }
  const entries = shallowRef<readonly PdfOutlineEntry[]>([
    { id: 'first', parentId: null, title: 'First', pageId: 'paper', expanded: false },
    { id: 'second', parentId: null, title: 'Second', pageId: 'paper', expanded: false },
  ])
  let release = () => {}, reenter = () => {}
  const gate = new Promise<void>(resolve => { release = resolve })
  const edit = vi.fn(async (changes: readonly PdfOutlineChange[], options: { signal?: AbortSignal }) => {
    await gate
    if (options.signal?.aborted || !state.changed) return false
    state.actual++; revision.value = state.actual
    for (const change of changes) {
      if (change.kind === 'delete') entries.value = entries.value.filter(entry => entry.id !== change.id)
      else if (change.kind === 'update') entries.value = entries.value.map(entry => entry.id === change.id ? { ...entry,
        ...(change.title === undefined ? {} : { title: change.title }) } : entry)
    }
    reenter()
    return true
  })
  const pdf = { getId: () => 'outline-pdf', getRevision: () => state.actual, can: () => true,
    getPages: () => [{ id: 'paper', width: 240, height: 320, rotation: 0, sourceIndex: 0 }], editOutline: edit } as unknown as FPdf
  const restored = vi.fn(), report = vi.fn()
  const queue: PdfRasterQueue = { run<T>(render: () => Promise<T>, _signal: AbortSignal, _thumbnail: boolean): Promise<T> { return render() } }
  const controller = scope.run(() => usePdfOutlineEdit({ pdf: () => pdf, studio: () => studio, revision, enabled,
    entries: () => entries.value, pageId, queue, captureFocus: () => restored, report }))!
  return { studio, scope, revision, pageId, enabled, state, entries, edit, controller, restored, report,
    release: () => release(), reenter: (callback: () => void) => { reenter = callback },
    dispose: () => { scope.stop(); studio.dispose() } }
}

describe('PDF bookmark task, retained draft and publication feedback', () => {
  it('accepts its own one-revision result and closes the owned dialog once', async () => {
    const h = fixture()
    try {
      expect(h.controller.open('edit', false, 'first')).toBe(true)
      const pending = h.controller.apply({ kind: 'update', id: 'first', title: 'Updated' })
      expect(h.controller.busy.value).toBe(true)
      h.release(); await pending; await nextTick()
      expect(h.entries.value[0]?.title).toBe('Updated'); expect(h.state.actual).toBe(5)
      expect(h.controller.selected.value).toBe('first'); expect(h.controller.request.value).toBeUndefined()
      h.controller.closed(); expect(h.restored).toHaveBeenCalledOnce()
      h.controller.closed(); expect(h.restored).toHaveBeenCalledOnce()
      expect(h.report).not.toHaveBeenCalled()
    } finally { h.dispose() }
  })

  it('keeps a draft during a temporary command lock and can submit after release', async () => {
    const h = fixture()
    try {
      expect(h.controller.open('edit', false, 'first')).toBe(true)
      const request = h.controller.request.value
      const lock = h.studio.acquireCommandLock([PDF_COMMANDS.editOutline], { id: 'outline-test', message: 'Locked' }, { unitId: 'outline-pdf' })
      await nextTick(); await h.controller.apply({ kind: 'update', id: 'first', title: 'Retained' })
      expect(h.controller.request.value).toBe(request); expect(h.edit).not.toHaveBeenCalled()
      lock.dispose()
      const pending = h.controller.apply({ kind: 'update', id: 'first', title: 'Retained' })
      h.release(); await pending
      expect(h.entries.value[0]?.title).toBe('Retained'); expect(h.state.actual).toBe(5)
    } finally { h.dispose() }
  })

  it('reports a native no-change without closing the original request', async () => {
    const h = fixture()
    try {
      h.controller.open('edit', false, 'first'); const request = h.controller.request.value
      h.state.changed = false
      const pending = h.controller.apply({ kind: 'update', id: 'first', title: 'Same' })
      h.release(); await pending
      expect(h.controller.request.value).toBe(request); expect(h.controller.error.value).toBe('书签设置未更改。')
      expect(h.state.actual).toBe(4); expect(h.controller.busy.value).toBe(false)
    } finally { h.dispose() }
  })

  it.each(['selection', 'revision', 'new-dialog', 'scope'] as const)('leaves a reentrant %s intact after content publication', async kind => {
    const h = fixture()
    try {
      h.controller.open('edit', false, 'first')
      h.reenter(() => {
        if (kind === 'selection') h.controller.select('second')
        else if (kind === 'revision') { h.state.actual++; h.revision.value = h.state.actual; h.controller.select('second') }
        else if (kind === 'new-dialog') { h.controller.close(false); expect(h.controller.open('edit', false, 'second')).toBe(true) }
        else h.scope.stop()
      })
      const pending = h.controller.apply({ kind: 'update', id: 'first', title: 'Committed' })
      h.release(); await pending; await nextTick(); h.controller.closed()
      expect(h.entries.value[0]?.title).toBe('Committed'); expect(h.state.actual).toBe(kind === 'revision' ? 6 : 5)
      expect(h.restored).not.toHaveBeenCalled()
      if (kind === 'selection' || kind === 'revision') expect(h.controller.selected.value).toBe('second')
      if (kind === 'new-dialog') expect(h.controller.request.value?.id).toBe('second')
      if (kind === 'scope') expect(h.controller.open('edit', false, 'first')).toBe(false)
    } finally { h.dispose() }
  })

  it.each(['page', 'disabled', 'scope'] as const)('aborts a pending %s owner before native publication', async kind => {
    const h = fixture()
    try {
      h.controller.open('edit', false, 'first')
      const pending = h.controller.apply({ kind: 'update', id: 'first', title: 'Stale' })
      if (kind === 'page') h.pageId.value = 'other'
      else if (kind === 'disabled') h.enabled.value = false
      else h.scope.stop()
      await nextTick(); h.release(); await pending
      expect(h.entries.value[0]?.title).toBe('First'); expect(h.state.actual).toBe(4)
      expect(h.controller.request.value).toBeUndefined(); expect(h.restored).not.toHaveBeenCalled()
    } finally { h.dispose() }
  })
})
