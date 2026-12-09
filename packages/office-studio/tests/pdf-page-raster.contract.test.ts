import { effectScope, nextTick, ref, shallowRef } from 'vue'
import { afterEach, describe, expect, it, vi } from 'vitest'
import type { FPdf } from '../src/api/pdf-facade.ts'
import type { PdfPage } from '../src/features/pdf/pdf-page-plan.ts'
import { usePdfPageRaster } from '../src/components/pdf/use-pdf-page-raster.ts'
import type { PdfRasterQueue } from '../src/components/pdf/pdf-raster-queue.ts'
import { deferredPdfRaster, pdfRasterFixture, settlePdfRaster } from './helpers/pdf-raster-fixture.ts'

afterEach(() => vi.unstubAllGlobals())

function fixture() {
  const browser = pdfRasterFixture(), scope = effectScope()
  const page = shallowRef<PdfPage>({ id: 'page', sourceIndex: null, width: 300, height: 400, rotation: 0 })
  const revision = ref(3), dpi = ref(72), annotations = ref(true), enabled = ref(true), owner = shallowRef<unknown>({ user: 'author' })
  const requests: { signal: AbortSignal; task: ReturnType<typeof deferredPdfRaster> }[] = []
  const can = vi.fn(() => true)
  const renderPage = vi.fn((_id: string, options: { signal: AbortSignal }) => {
    const task = deferredPdfRaster()
    requests.push({ signal: options.signal, task })
    return task.promise
  })
  const pdf = { can, getRevision: () => revision.value, renderPage } as unknown as FPdf
  const queue: PdfRasterQueue = { run: render => render() }
  const raster = scope.run(() => usePdfPageRaster({ pdf: () => pdf, page: () => page.value,
    owner: () => owner.value, revision: () => revision.value, dpi: () => dpi.value, includeAnnotations: () => annotations.value,
    queue: () => queue, background: () => false, enabled: () => enabled.value, ownerDocument: () => browser.document }))!
  const complete = async (value: number) => { requests.at(-1)!.task.resolve(browser.image(value)); await settlePdfRaster() }
  const edit = () => { page.value = { ...page.value, contentObjects: [] }; revision.value++ }
  return { ...browser, scope, page, revision, dpi, annotations, enabled, owner, requests, can, renderPage, raster, complete, edit }
}

describe('PDF page raster ownership and frame replacement', () => {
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
