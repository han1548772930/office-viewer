import { effectScope, nextTick, ref, shallowRef } from 'vue'
import { afterEach, describe, expect, it, vi } from 'vitest'
import type { FPdf } from '../src/api/pdf-facade.ts'
import { normalizeContentObject, type PdfContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import type { PdfPage } from '../src/features/pdf/pdf-page-plan.ts'
import { usePdfObjectPreview } from '../src/components/pdf/use-pdf-object-preview.ts'
import type { PdfObjectPreview } from '../src/components/pdf/use-pdf-object-pointer.ts'
import type { PdfRasterQueue } from '../src/components/pdf/pdf-raster-queue.ts'
import { deferredPdfRaster, pdfRasterFixture, settlePdfRaster } from './helpers/pdf-raster-fixture.ts'

afterEach(() => vi.unstubAllGlobals())

function fixture() {
  const browser = pdfRasterFixture(), scope = effectScope()
  const page = shallowRef<PdfPage>({ id: 'page', sourceIndex: null, width: 300, height: 400, rotation: 0 })
  const selected = shallowRef<PdfContentObject | undefined>({ ...normalizeContentObject({ kind: 'rectangle', bounds: [.2, .2, .6, .5] }),
    id: 'object', basisRotation: 0 })
  const revision = ref(3), dpi = ref(72), width = ref(300), height = ref(400), annotations = ref(true)
  const enabled = ref(true), ready = ref(true), owner = shallowRef<unknown>({ user: 'author' })
  const ownerDocument = shallowRef<Document | undefined>(browser.document)
  const pointer = shallowRef<PdfObjectPreview>()
  const requests: { signal: AbortSignal; task: ReturnType<typeof deferredPdfRaster> }[] = []
  const can = vi.fn((_action: string) => true)
  const renderPage = vi.fn((_id: string, options: { signal: AbortSignal }) => {
    const task = deferredPdfRaster()
    requests.push({ signal: options.signal, task })
    return task.promise
  })
  const pressedImage = ref<string>()
  const getImagePreviewSource = vi.fn(async () => new Blob())
  const pdf = { can, renderPage, getImagePreviewSource } as unknown as FPdf
  const queue: PdfRasterQueue = { run: render => render() }
  const preview = scope.run(() => usePdfObjectPreview({ pdf: () => pdf, page: () => page.value,
    owner: () => owner.value, revision: () => revision.value, dpi: () => dpi.value, width: () => width.value, height: () => height.value,
    includeAnnotations: () => annotations.value, queue: () => queue, enabled: () => enabled.value, ready: () => ready.value,
    selected: () => selected.value, preview: () => pointer.value, ownerDocument: () => ownerDocument.value,
    pressedImage: () => pressedImage.value }))!
  const start = async () => { pointer.value = { kind: 'rectangle', bounds: [.3, .3, .7, .6], angle: 28.5, flipX: false, moving: true }; await nextTick() }
  const complete = async () => { requests.at(-1)!.task.resolve(browser.image(4)); await settlePdfRaster() }
  return { ...browser, scope, page, selected, revision, dpi, width, height, annotations, enabled, ready, owner,
    pointer, requests, can, renderPage, preview, start, complete, ownerDocument, pressedImage, getImagePreviewSource }
}

function imageFixture() {
  const h = fixture()
  h.selected.value = { ...normalizeContentObject({ kind: 'image', bounds: [.1, .1, .5, .5], flipX: true,
    image: { assetId: 'sample', width: 100, height: 80, crop: [.25, 0, .75, 1], opacity: .5 } }), id: 'object', basisRotation: 0 }
  h.pressedImage.value = 'object'
  return h
}

describe('PDF native object preview ownership and Canvas lifetime', () => {
  it('prepares once on press, then paints the exact release geometry even before the next move frame', async () => {
    const h = imageFixture(), bitmap = { width: 100, height: 80, close: vi.fn() }
    vi.stubGlobal('createImageBitmap', async () => bitmap)
    try {
      await settlePdfRaster()
      await h.complete()
      expect(h.preview.frame.value).toBeUndefined()
      h.pointer.value = { kind: 'image', bounds: [.2, .2, .6, .6], angle: 0, flipX: true, moving: true }
      await nextTick()
      expect(h.preview.frame.value?.overlay).toMatchObject({ source: bitmap, flipX: true, opacity: .5,
        sourceRect: { x: .25, y: 0, width: .5, height: 1 } })
      const canvas = h.preview.frame.value!.canvas
      const context = { save: vi.fn(), restore: vi.fn(), translate: vi.fn(), rotate: vi.fn(), scale: vi.fn(), drawImage: vi.fn() }
      Object.assign(canvas, { getContext: () => context })
      h.pointer.value = undefined
      h.pressedImage.value = undefined
      const final = { objectId: 'object', bounds: [.25, .25, .75, .75] as const, angle: 90 }
      expect(h.preview.takeFrame(final)).toMatchObject({ canvas, transform: final })
      expect(context.translate).toHaveBeenCalledWith(1.5, 1)
      expect(context.rotate).toHaveBeenCalledWith(Math.PI / 2)
      expect(context.scale).toHaveBeenCalledWith(-1, 1)
      expect(context.drawImage).toHaveBeenCalledWith(bitmap, 25, 0, 50, 80, -.75, -.5, 1.5, 1)
      expect(bitmap.close).toHaveBeenCalledTimes(1)
      expect(h.renderPage).toHaveBeenCalledTimes(1)
    } finally { h.scope.stop() }
  })

  it('disposes a decoded image arriving after a page switch', async () => {
    const h = imageFixture(), bitmap = { close: vi.fn() }
    let finish!: () => void
    vi.stubGlobal('createImageBitmap', () => new Promise(resolve => { finish = () => resolve(bitmap) }))
    try {
      await settlePdfRaster()
      await h.complete()
      h.page.value = { ...h.page.value, id: 'another-page' }
      finish()
      await settlePdfRaster()
      expect(bitmap.close).toHaveBeenCalledTimes(1)
      expect(h.preview.frame.value).toBeUndefined()
    } finally { h.scope.stop() }
  })

  it('uses native movement without reading image assets when copying is forbidden', async () => {
    const h = imageFixture()
    h.can.mockImplementation(action => action !== 'copy')
    try {
      await settlePdfRaster()
      expect(h.renderPage).not.toHaveBeenCalled()
      h.pointer.value = { kind: 'image', bounds: [.2, .2, .6, .6], angle: 0, flipX: true, moving: true }
      await nextTick()
      await h.complete()
      expect(h.getImagePreviewSource).not.toHaveBeenCalled()
      expect(h.preview.frame.value?.transform).toMatchObject({ objectId: 'object', bounds: h.pointer.value.bounds })
    } finally { h.scope.stop() }
  })

  it('renders the displayed transform without changing the selected model and publishes a real native Canvas', async () => {
    const h = fixture()
    try {
      const selected = h.selected.value
      await h.start()
      expect(h.renderPage).toHaveBeenCalledWith('page', expect.objectContaining({ dpi: 72, includeAnnotations: true,
        contentObjectPreview: { objectId: 'object', bounds: [.3, .3, .7, .6], angle: 28.5 } }))
      expect(h.preview.frame.value).toBeUndefined()
      await h.complete()
      expect(h.preview.frame.value).toMatchObject({ version: 1, transform: { objectId: 'object', angle: 28.5 } })
      expect(h.writes.at(-1)![0]).toBe(4)
      expect(h.selected.value).toBe(selected)
      expect(h.revision.value).toBe(3)
    } finally { h.scope.stop() }
  })

  it.each(['owner', 'page', 'revision', 'dpi', 'width', 'height', 'annotations', 'enabled', 'ready', 'document', 'selected'] as const)(
    'aborts and clears a published preview when %s changes and rejects the late result', async field => {
      const h = fixture()
      try {
        await h.start(); await h.complete()
        const canvas = h.preview.frame.value!.canvas, request = h.requests[0]!
        if (field === 'owner') h.owner.value = {}
        else if (field === 'page') h.page.value = { ...h.page.value, id: 'another-page' }
        else if (field === 'revision') h.revision.value++
        else if (field === 'dpi') h.dpi.value++
        else if (field === 'width') h.width.value++
        else if (field === 'height') h.height.value++
        else if (field === 'annotations') h.annotations.value = false
        else if (field === 'enabled') h.enabled.value = false
        else if (field === 'ready') h.ready.value = false
        else if (field === 'document') h.ownerDocument.value = undefined
        else h.selected.value = undefined
        expect(request.signal.aborted).toBe(true)
        expect(h.preview.frame.value).toBeUndefined()
        expect([canvas.width, canvas.height]).toEqual([1, 1])
        await nextTick()
        expect(h.writes).toHaveLength(1)
      } finally { h.scope.stop() }
    },
  )

  it('refuses late native output after edit permission is revoked', async () => {
    const h = fixture()
    try {
      await h.start()
      h.can.mockImplementation(action => action !== 'edit')
      await h.complete()
      expect(h.preview.frame.value).toBeUndefined()
      expect(h.canvases).toEqual([])
    } finally { h.scope.stop() }
  })

  it('releases the preview backing store on cancellation but transfers a committed frame without clearing its pixels', async () => {
    const h = fixture()
    try {
      await h.start(); await h.complete()
      const completed = h.preview.takeFrame()!
      expect(h.requests[0]!.signal.aborted).toBe(true)
      expect(h.preview.frame.value).toBeUndefined()
      h.pointer.value = undefined; await nextTick()
      expect([completed.canvas.width, completed.canvas.height]).toEqual([3, 2])
      await h.start(); await h.complete()
      const canceled = h.preview.frame.value!.canvas
      expect(canceled).not.toBe(completed.canvas)
      h.pointer.value = undefined; await nextTick()
      expect([canceled.width, canceled.height]).toEqual([1, 1])
      expect([completed.canvas.width, completed.canvas.height]).toEqual([3, 2])
      completed.canvas.width = completed.canvas.height = 1
    } finally { h.scope.stop() }
  })

  it('aborts unfinished work on scope disposal and never publishes or allocates a late Canvas', async () => {
    const h = fixture()
    await h.start()
    h.scope.stop()
    expect(h.requests[0]!.signal.aborted).toBe(true)
    await h.complete()
    expect(h.preview.frame.value).toBeUndefined()
    expect(h.canvases).toEqual([])
  })

  it('reports the native error without committing any model geometry', async () => {
    const h = fixture()
    try {
      await h.start()
      h.requests[0]!.task.reject(new Error('Native budget exceeded'))
      await settlePdfRaster()
      expect(h.preview.error.value).toBe('Native budget exceeded')
      expect(h.preview.frame.value).toBeUndefined()
      expect(h.selected.value!.bounds).toEqual([.2, .2, .6, .5])
      expect(h.revision.value).toBe(3)
    } finally { h.scope.stop() }
  })
})
