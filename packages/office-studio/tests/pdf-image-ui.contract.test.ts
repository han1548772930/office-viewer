// Deferred UI ownership drafts. Production Worker/native reopening is covered by browser drafts.
import { effectScope, nextTick, ref } from 'vue'
import { expect, test, vi } from 'vitest'
import type { FPdf } from '../src/api/pdf-facade.ts'
import type { OfficeStudio } from '../src/api/office-studio.ts'
import { normalizeContentObject, type PdfContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import type { PdfObjectTool } from '../src/components/pdf/pdf-content-interaction.ts'
import type { PdfRasterQueue } from '../src/components/pdf/pdf-raster-queue.ts'
import { usePdfContentObjects } from '../src/components/pdf/use-pdf-content-objects.ts'

function fixture(cleanup: (callback: () => void) => void) {
  const scope = effectScope(), revision = ref(0), visible = ref(true), editable = ref(true), mode = ref<PdfObjectTool | null>(null)
  const page = ref({ id: 'image-page', width: 200, height: 300, rotation: 0 as const, sourceIndex: null })
  const objects = ref<readonly PdfContentObject[]>([]), user = ref('owner'), focus = vi.fn(), report = vi.fn()
  let resolveImage: (result: string | null) => void = () => { throw new Error('No pending image') }
  const addImage = vi.fn(() => new Promise<string | null>(resolve => { resolveImage = resolve }))
  const pdf = { getRevision: () => revision.value, can: (action: string) => action === 'view' || editable.value,
    getId: () => 'image-pdf', getContentObjects: () => objects.value, addImage } as unknown as FPdf
  const studio = { get currentUserId() { return user.value }, isDisposed: false, getCommandDisabledReasons: () => [] } as unknown as OfficeStudio
  const queue = { run: (operation: () => Promise<string | null>) => operation() } as unknown as PdfRasterQueue
  const content = scope.run(() => usePdfContentObjects({ pdf: () => pdf, studio: () => studio, revision, page: () => page.value,
    editable, mode, visible: () => visible.value, focus, report, queue, stopOtherTools: vi.fn() }))!
  cleanup(() => scope.stop())
  return { scope, content, addImage, revision, visible, editable, mode, page, user, objects, focus, report,
    file: new File([new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10])], 'image.png', { type: 'image/png' }),
    async finish(result: string | null = 'inserted-image') {
      if (result) { objects.value = [{ ...normalizeContentObject({ kind: 'image', bounds: [.2, .3, .8, .7],
        image: { assetId: 'image-asset', width: 12, height: 8, crop: [0, 0, 1, 1] } }), id: result, basisRotation: 0 }]; revision.value++ }
      resolveImage(result)
      await Promise.resolve(); await nextTick()
    },
  }
}

test('selecting a file inserts immediately and selects the committed image without opening the property panel', async context => {
  const f = fixture(context.onTestFinished)
  expect(f.content.chooseImage()).toBe(true)
  f.content.confirmImage(f.file)
  expect(f.addImage).toHaveBeenCalledWith('image-page', f.file, undefined, { signal: expect.any(AbortSignal) })
  expect(f.content.imageBusy.value).toBe(true)
  expect(f.content.imageRequest.value).toBeDefined()
  expect(f.mode.value).not.toBe('image')
  await f.finish()
  expect(f.content.imageRequest.value).toBeUndefined()
  expect(f.content.imageBusy.value).toBe(false)
  expect(f.content.selected.value?.id).toBe('inserted-image')
  expect(f.content.panelOpen.value).toBe(false)
  expect(f.mode.value).toBe('select-object')
})

test('manual placement waits for canvas bounds and then uses the same image command', async context => {
  const f = fixture(context.onTestFinished), bounds = [.2, .3, .8, .7] as const
  f.content.chooseImage(); f.content.confirmImage(f.file, 'manual')
  expect(f.addImage).not.toHaveBeenCalled()
  expect(f.mode.value).toBe('image')
  expect(f.content.imageRequest.value).toBeUndefined()
  expect(f.content.create({ kind: 'image', bounds }, f.revision.value)).toBeUndefined()
  expect(f.addImage).toHaveBeenCalledWith('image-page', f.file, bounds, { signal: expect.any(AbortSignal) })
  await f.finish()
  expect(f.content.selected.value?.id).toBe('inserted-image')
  expect(f.revision.value).toBe(1)
})

test('a refused default insertion retains the file dialog and its retry feedback', async context => {
  const f = fixture(context.onTestFinished)
  f.content.chooseImage(); f.content.confirmImage(f.file)
  await f.finish(null)
  expect(f.content.imageRequest.value).toBeDefined()
  expect(f.content.imageError.value).toBe('图片命令未提交。')
  expect(f.content.imageBusy.value).toBe(false)
  expect(f.revision.value).toBe(0)
  expect(f.report).not.toHaveBeenCalled()
  f.content.confirmImage(f.file)
  await f.finish()
  expect(f.addImage).toHaveBeenCalledTimes(2)
  expect(f.content.imageRequest.value).toBeUndefined()
})

test.each(['cancel', 'hide', 'user', 'page', 'permission', 'dispose'] as const)('a late image does not restore a stale UI after %s', async (change, context) => {
  const f = fixture(context.onTestFinished)
  f.content.chooseImage(); f.content.confirmImage(f.file)
  if (change === 'cancel') f.content.cancelImage()
  else if (change === 'hide') f.visible.value = false
  else if (change === 'user') f.user.value = 'another-author'
  else if (change === 'page') f.page.value = { ...f.page.value, id: 'another-page' }
  else if (change === 'permission') f.editable.value = false
  else f.scope.stop()
  await nextTick()
  const focusCalls = f.focus.mock.calls.length
  await f.finish()
  expect(f.content.selected.value).toBeUndefined()
  expect(f.content.imageRequest.value).toBeUndefined()
  expect(f.focus.mock.calls).toHaveLength(focusCalls)
  expect(f.report).not.toHaveBeenCalled()
})
