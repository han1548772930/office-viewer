import { effectScope, nextTick, ref, shallowRef } from 'vue'
import { afterEach, describe, expect, it, vi } from 'vitest'
import type { FPdf } from '../src/api/pdf-facade.ts'
import type { PdfPage } from '../src/features/pdf/pdf-page-plan.ts'
import { usePdfPageRaster } from '../src/components/pdf/use-pdf-page-raster.ts'
import type { PdfRasterQueue } from '../src/components/pdf/pdf-raster-queue.ts'
import { newPdfTable } from '../src/features/pdf/pdf-structured-content.ts'
import type { PdfStructuredContent, PdfTableContent } from '../src/features/pdf/pdf-structured-content.ts'
import type { PdfAnnotationBounds } from '../src/features/pdf/pdf-annotation-model.ts'
import { deferredPdfRaster, pdfRasterFixture, settlePdfRaster } from './helpers/pdf-raster-fixture.ts'

afterEach(() => vi.unstubAllGlobals())

function fixture(editing?: { id: string; body?: PdfStructuredContent; bounds?: PdfAnnotationBounds }) {
  const browser = pdfRasterFixture(), scope = effectScope()
  const page = shallowRef<PdfPage>({ id: 'page', sourceIndex: null, width: 300, height: 400, rotation: 0 })
  const revision = ref(3), dpi = ref(72), annotations = ref(true), enabled = ref(true), owner = shallowRef<unknown>({ user: 'author' })
  const editingId = ref<string | undefined>(editing?.id), editingBody = shallowRef(editing?.body), editingBounds = shallowRef(editing?.bounds)
  const requests: { signal: AbortSignal; body?: PdfStructuredContent; bounds?: PdfAnnotationBounds; task: ReturnType<typeof deferredPdfRaster> }[] = []
  const can = vi.fn(() => true)
  const renderPage = vi.fn((_id: string, options: { signal: AbortSignal; editingContentObjectBody?: PdfStructuredContent; editingContentObjectBounds?: PdfAnnotationBounds }) => {
    const task = deferredPdfRaster()
    requests.push({ signal: options.signal, body: options.editingContentObjectBody, bounds: options.editingContentObjectBounds, task })
    return task.promise
  })
  const pdf = { can, getRevision: () => revision.value, renderPage } as unknown as FPdf
  const queue: PdfRasterQueue = { run: render => render() }
  const raster = scope.run(() => usePdfPageRaster({ pdf: () => pdf, page: () => page.value,
    owner: () => owner.value, revision: () => revision.value, dpi: () => dpi.value, includeAnnotations: () => annotations.value,
    queue: () => queue, background: () => false, enabled: () => enabled.value, ownerDocument: () => browser.document,
    editingContentObjectId: () => editingId.value, editingContentObjectBody: () => editingBody.value, editingContentObjectBounds: () => editingBounds.value }))!
  const complete = async (value: number) => { requests.at(-1)!.task.resolve(browser.image(value)); await settlePdfRaster() }
  const edit = () => { page.value = { ...page.value, contentObjects: [] }; revision.value++ }
  return { ...browser, scope, page, revision, dpi, annotations, enabled, owner, requests, can, renderPage, raster, complete, edit, editingId, editingBody, editingBounds }
}

describe('PDF page raster ownership and frame replacement', () => {
  it('finishes one raster during zoom and requests only the latest DPI', async () => {
    const h = fixture(), first = h.requests[0]!
    try {
      h.dpi.value = 84; await nextTick()
      h.dpi.value = 96; await nextTick()
      h.dpi.value = 144; await nextTick()
      expect(h.renderPage).toHaveBeenCalledTimes(1)
      expect(first.signal.aborted).toBe(false)

      await h.complete(1)
      expect(h.raster.frame.value?.version).toBe(1)
      expect(h.renderPage).toHaveBeenCalledTimes(2)
      expect(h.renderPage).toHaveBeenLastCalledWith('page', expect.objectContaining({ dpi: 144 }))
      await h.complete(2)
      expect(h.writes.map(data => data[0])).toEqual([1, 2])
      expect(h.raster.loading.value).toBe(false)
    } finally { h.scope.stop() }
  })

  it('cancels a zooming page on content changes and renders its new revision at the current DPI', async () => {
    const h = fixture(), first = h.requests[0]!
    try {
      h.dpi.value = 81; await nextTick()
      h.edit(); await nextTick()
      expect(first.signal.aborted).toBe(true)
      expect(h.renderPage).toHaveBeenCalledTimes(2)
      expect(h.renderPage).toHaveBeenLastCalledWith('page', expect.objectContaining({ dpi: 81 }))
      first.task.resolve(h.image(1)); await settlePdfRaster()
      expect(h.writes).toEqual([])
      await h.complete(2)
      expect(h.writes.map(data => data[0])).toEqual([2])
    } finally { h.scope.stop() }
  })

  // Unified-validation drafts for text-free native backing reuse.
  it('keeps the in-flight backing request while current paragraph text and runs change', async () => {
    const body: PdfStructuredContent = { kind: 'paragraph', blocks: [{ id: 'first', text: 'Before',
      textRuns: [{ start: 0, end: 6, textStyle: { bold: true } }] }] }
    const h = fixture({ id: 'object', body }), initial = h.requests[0]!
    try {
      for (const text of ['Input', 'Input with more text', '最终输入']) {
        h.editingBody.value = { kind: 'paragraph', blocks: [{ id: 'first', text,
          textRuns: [{ start: 0, end: text.length, textStyle: { italic: true, fontSize: 28 } }] }] }
        await nextTick()
        expect(h.renderPage).toHaveBeenCalledTimes(1)
        expect(initial.signal.aborted).toBe(false)
        expect(h.raster.loading.value).toBe(true)
      }
      initial.task.resolve(h.image(7)); await settlePdfRaster()
      expect(h.raster.frame.value).toMatchObject({ editingContentObjectId: 'object', version: 1 })
      expect(h.writes.map(data => data[0])).toEqual([7])
      expect(h.editingBody.value).toMatchObject({ blocks: [{ text: '最终输入' }] })
      expect(initial.body).toBe(body)
    } finally { h.scope.stop() }
  })

  it('reuses a completed table backing during cell text and temporary run changes', async () => {
    const table = newPdfTable(1, 2), body = { ...table, cells: table.cells.map(cell => ({ ...cell, text: 'Before',
      textRuns: [{ start: 0, end: 6, textStyle: { bold: true } }] })) }
    const h = fixture({ id: 'table', body })
    try {
      await h.complete(1)
      const before = h.raster.frame.value
      h.editingBody.value = { ...body, cells: body.cells.map(cell => ({ ...cell, text: 'After',
        textRuns: [{ start: 0, end: 5, textStyle: { italic: true } }] })) }
      await nextTick()
      expect(h.renderPage).toHaveBeenCalledTimes(1)
      expect(h.raster.frame.value).toBe(before)
      expect(h.raster.loading.value).toBe(false)
      expect(h.writes).toHaveLength(1)
    } finally { h.scope.stop() }
  })

  it.each(['row-size', 'column-size', 'merge', 'cell-padding', 'cell-border', 'theme', 'record-structure'] as const)
  ('rerenders the backing after a table %s change while preserving the previous visible frame', async field => {
    const body = newPdfTable(2, 2), h = fixture({ id: 'table', body })
    try {
      await h.complete(1)
      const before = h.raster.frame.value
      let changed: PdfTableContent
      if (field === 'row-size') changed = { ...body, rowSizes: [40, body.rowSizes[1]!] }
      else if (field === 'column-size') changed = { ...body, columnSizes: [120, body.columnSizes[1]!] }
      else if (field === 'merge') changed = { ...body, merges: [{ top: 0, left: 0, bottom: 0, right: 1 }] }
      else if (field === 'cell-padding') changed = { ...body, defaultCellStyle: { ...body.defaultCellStyle, padding: { top: 8, right: 4, bottom: 8, left: 4 } } }
      else if (field === 'cell-border') changed = { ...body, cells: body.cells.map((cell, index) => index ? cell
        : { ...cell, style: { ...cell.style, borders: { top: { color: '#ff0000', width: 2 } } } }) }
      else if (field === 'theme') changed = { ...body, theme: { styleId: 'dark', options: { bandRow: true } } }
      else changed = { ...body, rowCount: 3, rowSizes: [...body.rowSizes, 27],
        cells: [...body.cells, { id: 'extra-a', text: '' }, { id: 'extra-b', text: '' }] }
      h.editingBody.value = changed; await nextTick()
      expect(h.renderPage).toHaveBeenCalledTimes(2)
      expect(h.raster.frame.value).toBe(before)
      expect(h.raster.loading.value).toBe(true)
      expect(h.requests.at(-1)!.body).toBe(changed)
      await h.complete(2)
      expect(h.raster.frame.value!.version).toBeGreaterThan(before!.version)
      expect(h.writes.map(data => data[0])).toEqual([1, 2])
    } finally { h.scope.stop() }
  })

  it('reuses pending and completed backing when auto-fit returns equal finite coordinates in a new array', async () => {
    const body: PdfStructuredContent = { kind: 'paragraph', blocks: [{ id: 'first', text: 'Text' }] }
    const h = fixture({ id: 'object', body, bounds: [.1, .2, .7, .8] }), initial = h.requests[0]!
    try {
      h.editingBounds.value = [.1, .2, .7, .8]; await nextTick()
      expect(h.renderPage).toHaveBeenCalledTimes(1)
      expect(initial.signal.aborted).toBe(false)
      await h.complete(1)
      const before = h.raster.frame.value
      h.editingBounds.value = [.1, .2, .7, .8]; await nextTick()
      expect(h.renderPage).toHaveBeenCalledTimes(1)
      expect(h.raster.frame.value).toBe(before)
      expect(h.writes).toHaveLength(1)
    } finally { h.scope.stop() }
  })

  it('aborts a pending backing after an actual auto-fit coordinate change and rejects its old pixels', async () => {
    const body: PdfStructuredContent = { kind: 'paragraph', blocks: [{ id: 'first', text: 'Text' }] }
    const h = fixture({ id: 'object', body, bounds: [.1, .2, .7, .8] }), initial = h.requests[0]!
    try {
      h.editingBounds.value = [.1, .2, .7, .9]; await nextTick()
      expect(initial.signal.aborted).toBe(true)
      expect(h.renderPage).toHaveBeenCalledTimes(2)
      initial.task.resolve(h.image(5)); await settlePdfRaster()
      expect(h.writes).toEqual([])
      await h.complete(9)
      expect(h.writes.map(data => data[0])).toEqual([9])
      expect(h.requests.at(-1)!.bounds).toEqual([.1, .2, .7, .9])
    } finally { h.scope.stop() }
  })

  it('invalidates text-free backing on object selection and exit from editing', async () => {
    const body: PdfStructuredContent = { kind: 'paragraph', blocks: [{ id: 'first', text: 'Text' }] }
    const h = fixture({ id: 'first-object', body })
    try {
      await h.complete(1)
      h.editingId.value = 'second-object'; await nextTick()
      expect(h.renderPage).toHaveBeenCalledTimes(2)
      await h.complete(2)
      expect(h.raster.frame.value!.editingContentObjectId).toBe('second-object')
      h.editingId.value = undefined; h.editingBody.value = undefined; await nextTick()
      expect(h.renderPage).toHaveBeenCalledTimes(3)
      await h.complete(3)
      expect(h.raster.frame.value!.editingContentObjectId).toBeUndefined()
      expect(h.writes.map(data => data[0])).toEqual([1, 2, 3])
    } finally { h.scope.stop() }
  })

  it('still clears an input backing synchronously when permission ownership changes during text-only typing', async () => {
    const body: PdfStructuredContent = { kind: 'paragraph', blocks: [{ id: 'first', text: 'Text' }] }
    const h = fixture({ id: 'object', body }), initial = h.requests[0]!
    try {
      h.editingBody.value = { kind: 'paragraph', blocks: [{ id: 'first', text: 'New text' }] }; await nextTick()
      expect(initial.signal.aborted).toBe(false)
      h.owner.value = { user: 'another' }
      expect(initial.signal.aborted).toBe(true)
      expect(h.raster.frame.value).toBeUndefined()
      await nextTick()
      initial.task.resolve(h.image(1)); await settlePdfRaster()
      expect(h.writes).toEqual([])
      await h.complete(2)
      expect(h.writes.map(data => data[0])).toEqual([2])
    } finally { h.scope.stop() }
  })

  it('keeps content visible during an immutable page edit and publishes only the completed native frame', async () => {
    const h = fixture()
    try {
      await h.complete(1)
      const before = h.raster.frame.value!
      h.edit(); await nextTick()
      expect(h.raster.loading.value).toBe(true)
      expect(h.raster.frame.value).toBe(before)
      expect(h.writes.at(-1)![0]).toBe(1)
      await h.complete(2)
      expect(h.raster.frame.value!.canvas).toBe(before.canvas)
      expect(h.raster.frame.value!.version).toBeGreaterThan(before.version)
      expect(h.writes.at(-1)![0]).toBe(2)
      expect(h.raster.loading.value).toBe(false)
    } finally { h.scope.stop() }
  })

  it('reuses an unaffected page across revisions and rerenders a changed resolution', async () => {
    const h = fixture()
    try {
      await h.complete(1)
      h.revision.value++; await nextTick()
      expect(h.renderPage).toHaveBeenCalledTimes(1)
      const before = h.raster.frame.value
      h.dpi.value = 96; await nextTick()
      expect(h.raster.frame.value).toBe(before)
      expect(h.renderPage).toHaveBeenCalledTimes(2)
      await h.complete(3)
      expect(h.writes.at(-1)![0]).toBe(3)
    } finally { h.scope.stop() }
  })

  it('transfers the drag Canvas until the committed page raster replaces it and releases both backing stores', async () => {
    const h = fixture()
    await h.complete(1)
    const original = h.raster.frame.value!.canvas
    const preview = h.document.createElement('canvas')
    preview.width = 3; preview.height = 2
    expect(h.raster.retain({ canvas: preview, version: 15 }, h.revision.value)).toBe(true)
    expect(h.raster.frame.value!.canvas).toBe(preview)
    expect([original.width, original.height]).toEqual([1, 1])
    h.edit(); await nextTick()
    expect(h.raster.frame.value!.canvas).toBe(preview)
    expect([preview.width, preview.height]).toEqual([3, 2])
    await h.complete(9)
    expect(h.raster.frame.value!.canvas).toBe(preview)
    expect(h.writes.at(-1)![0]).toBe(9)
    h.scope.stop()
    expect([preview.width, preview.height]).toEqual([1, 1])
    expect(h.raster.frame.value).toBeUndefined()
  })

  it('clears pixels and aborts synchronously on user-owner changes and rejects the old native result', async () => {
    const h = fixture()
    try {
      await h.complete(1)
      const original = h.raster.frame.value!.canvas
      h.edit(); await nextTick()
      const old = h.requests.at(-1)!
      h.owner.value = { user: 'other' }
      expect(h.raster.frame.value).toBeUndefined()
      expect([original.width, original.height]).toEqual([1, 1])
      expect(old.signal.aborted).toBe(true)
      await nextTick()
      old.task.resolve(h.image(7)); await settlePdfRaster()
      expect(h.writes.map(data => data[0])).toEqual([1])
      await h.complete(8)
      expect(h.raster.frame.value!.canvas).not.toBe(original)
      expect(h.writes.map(data => data[0])).toEqual([1, 8])
    } finally { h.scope.stop() }
  })

  it.each(['rotation', 'page', 'annotations'] as const)('clears an incompatible %s frame instead of showing the old page content', async field => {
    const h = fixture()
    try {
      await h.complete(1)
      if (field === 'rotation') h.page.value = { ...h.page.value, rotation: 90 }
      else if (field === 'page') h.page.value = { ...h.page.value, id: 'another-page' }
      else h.annotations.value = false
      await nextTick()
      expect(h.raster.frame.value).toBeUndefined()
      await h.complete(2)
      expect(h.raster.frame.value).toBeDefined()
    } finally { h.scope.stop() }
  })

  it('does not publish a late frame after permission denial', async () => {
    const h = fixture()
    try {
      h.can.mockImplementation(() => false)
      await h.complete(4)
      expect(h.raster.frame.value).toBeUndefined()
      expect(h.writes).toEqual([])
    } finally { h.scope.stop() }
  })

  it('rejects a stale completion when a permission provider changes the owner during authorization', async () => {
    const h = fixture()
    try {
      h.can.mockImplementationOnce(() => { h.owner.value = { user: 'changed-by-provider' }; return true })
      await h.complete(4)
      expect(h.raster.frame.value).toBeUndefined()
      expect(h.writes).toEqual([])
      expect(h.requests[0]!.signal.aborted).toBe(true)
      await h.complete(5)
      expect(h.writes.map(data => data[0])).toEqual([5])
    } finally { h.scope.stop() }
  })

  it('retains the last good frame on native failure and reports an error without publishing corrupt pixels', async () => {
    const h = fixture()
    try {
      await h.complete(1)
      const before = h.raster.frame.value
      h.edit(); await nextTick()
      h.requests.at(-1)!.task.reject(new Error('Native render failed'))
      await settlePdfRaster()
      expect(h.raster.frame.value).toBe(before)
      expect(h.raster.error.value).toBe('Native render failed')
      h.edit(); await nextTick()
      h.requests.at(-1)!.task.resolve({ width: 3, height: 2, pixels: new Uint8Array(8) })
      await settlePdfRaster()
      expect(h.raster.frame.value).toBe(before)
      expect(h.raster.error.value).toMatch(/像素尺寸/)
      expect(h.writes).toHaveLength(1)
    } finally { h.scope.stop() }
  })

  it('aborts on scope disposal and never recreates a Canvas from late native completion', async () => {
    const h = fixture(), request = h.requests[0]!
    h.scope.stop()
    expect(request.signal.aborted).toBe(true)
    request.task.resolve(h.image(5)); await settlePdfRaster()
    expect(h.canvases).toEqual([])
    expect(h.raster.frame.value).toBeUndefined()
  })
})
