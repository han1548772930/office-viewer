// Deferred drafts: run with the final unified validation, alongside real native-file/browser cases.
import { expect, test, vi } from 'vitest'
import { OFFICE_PLATFORM_SERVICES } from '../src/api/office-platform-services.ts'
import { PdfImageSourceTypes, type PdfImageResolveRequest } from '../src/features/pdf/pdf-image-source.ts'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { PDF_COMMANDS, pdfUnitsFor, type PdfImageInsertOptions } from '../src/api/pdf-facade.ts'
import { fitPdfImageCropRatio, movePdfImageCrop, PDF_FULL_IMAGE, pdfImageFrameAspect } from '../src/features/pdf/pdf-image-crop.ts'
import { pdfDefaultImageInsertionBounds, pdfImageCropFractions } from '../src/features/pdf/pdf-image-insertion.ts'
import type { NativePdfRequest } from '../src/features/pdf/pdf-native-client.ts'
import type { WasmTaskControl } from '../src/platform/wasm/task-protocol.ts'

const geometry = { width: 200, height: 300, rotation: 0 as const }
const png = () => new Blob([new Uint8Array([137, 80, 78, 71, 13, 10, 26, 10])], { type: 'image/png' })

test.each([0, 90, 180, 270] as const)('intrinsic image pixels retain their physical size on a page rotated %s degrees', rotation => {
  const page = { ...geometry, rotation }, bounds = pdfDefaultImageInsertionBounds(page, { width: 12, height: 8 })
  const [width, height] = rotation % 180 === 0 ? [page.width, page.height] : [page.height, page.width]
  expect((bounds[2] - bounds[0]) * width).toBeCloseTo(9)
  expect((bounds[3] - bounds[1]) * height).toBeCloseTo(6)
  expect(bounds[0] + bounds[2]).toBeCloseTo(1)
  expect(bounds[1] + bounds[3]).toBeCloseTo(1)
})

test.each([{ width: 2000, height: 400 }, { width: 400, height: 2000 }])('large images fit both axes without changing their aspect ratio: %j', image => {
  const bounds = pdfDefaultImageInsertionBounds(geometry, image)
  const width = (bounds[2] - bounds[0]) * geometry.width, height = (bounds[3] - bounds[1]) * geometry.height
  expect(width).toBeLessThanOrEqual(geometry.width * .6 + 1e-8)
  expect(height).toBeLessThanOrEqual(geometry.height * .6 + 1e-8)
  expect(width / height).toBeCloseTo(image.width / image.height)
  expect(Math.max(width / geometry.width, height / geometry.height)).toBeCloseTo(.6)
})

test('a smaller configured fraction preserves intrinsic-size and page limits', () => {
  const bounds = pdfDefaultImageInsertionBounds(geometry, { width: 800, height: 400 }, .3)
  expect((bounds[2] - bounds[0]) * geometry.width).toBeCloseTo(60)
  expect((bounds[3] - bounds[1]) * geometry.height).toBeCloseTo(30)
})

test.each([0, -1, .600001, Infinity, NaN])('reject an unproven image page fraction %s', ratio => {
  expect(() => pdfDefaultImageInsertionBounds(geometry, { width: 12, height: 8 }, ratio)).toThrow(RangeError)
})
test.each([0, -1, Infinity, NaN])('reject invalid intrinsic/page dimensions %s', value => {
  expect(() => pdfDefaultImageInsertionBounds(geometry, { width: value, height: 8 })).toThrow(RangeError)
  expect(() => pdfDefaultImageInsertionBounds({ ...geometry, height: value }, { width: 12, height: 8 })).toThrow(RangeError)
})

type Request = NativePdfRequest & { context: WasmTaskControl }
interface WorkerEntry { worker: WorkerStub; request: Request }
interface WorkerStub {
  onmessage: ((event: MessageEvent) => void) | null
  onerror: null
  onmessageerror: null
  terminated: number
  postMessage(request: Request): void
  terminate(): void
}
const metrics = { elapsedMs: 1, boundary: { inputCopies: 0, inputBytes: 0, outputCopies: 0, outputBytes: 0,
  rustBufferClones: 0, controlDtoConversions: 3, jsonConversions: 0 }, transport: { inputTransfers: 0, inputBytes: 0,
  outputTransfers: 0, outputBytes: 0, structuredResultMessages: 1 } }

function fixture(cleanup: (callback: () => void) => void) {
  const studio = new OfficeStudio({ currentUserId: 'image-author' }), units = pdfUnitsFor(studio), pdf = units.create(geometry)
  const waiting: ((entry: WorkerEntry) => void)[] = [], pending: WorkerEntry[] = [], workers: WorkerStub[] = []
  const spy = vi.spyOn(studio, 'createAuxiliaryWorker').mockImplementation(() => {
    const worker: WorkerStub = { onmessage: null, onerror: null, onmessageerror: null, terminated: 0,
      postMessage(request) { const entry = { worker, request }, next = waiting.shift(); if (next) next(entry); else pending.push(entry) },
      terminate() { worker.terminated++ },
    }
    workers.push(worker)
    return worker as unknown as Worker
  })
  cleanup(() => { studio.dispose(); spy.mockRestore() })
  return { studio, units, pdf, workers, pageId: pdf.getPages()[0]!.id,
    next: () => new Promise<WorkerEntry>(resolve => { const entry = pending.shift(); if (entry) resolve(entry); else waiting.push(resolve) }),
    reply: (entry: WorkerEntry, width = 12, height = 8) => entry.worker.onmessage?.({ data: {
      context: entry.request.context, metrics, width, height,
    } } as MessageEvent),
  }
}

test('page Facade defaults, explicit bounds and replacement share native inspection and one history per edit', async context => {
  const f = fixture(context.onTestFinished), page = f.pdf.getPageById(f.pageId)!, initial = f.pdf.getRevision()
  const insert = page.addImage(png()), firstRequest = await f.next()
  expect(firstRequest.request).toMatchObject({ type: 'inspectImage', format: 'png', context: { baseRevision: initial } })
  f.reply(firstRequest)
  const id = await insert, first = page.getContentObjects()[0]!
  expect(first.id).toBe(id)
  expect(first.bounds).toEqual(pdfDefaultImageInsertionBounds(geometry, { width: 12, height: 8 }))
  expect(f.pdf.getRevision()).toBe(initial + 1)
  expect(f.pdf.save().imageAssets).toHaveLength(1)
  expect(f.pdf.undo()).toBe(true)
  expect(page.getContentObjects()).toHaveLength(0)
  expect(f.pdf.save().imageAssets ?? []).toHaveLength(0)
  expect(f.pdf.canUndo()).toBe(false)
  expect(f.pdf.redo()).toBe(true)
  expect(page.getContentObjects()[0]!.id).toBe(id)
  const crop = [.25, 0, 1, .875] as const
  expect(page.updateContentObject(id!, { image: { ...first.image!, crop } })).toBe(true)
  const replacing = page.replaceImage(id!, png()), replacement = await f.next()
  f.reply(replacement, 8, 12)
  expect(await replacing).toBe(true)
  expect(page.getContentObjects()[0]).toMatchObject({ id, bounds: first.bounds, image: { crop, width: 8, height: 12 } })
  const explicit = [.1, .2, .5, .6] as const, adding = f.pdf.addImage(f.pageId, png(), explicit), request = await f.next()
  f.reply(request)
  expect(await adding).toBe(page.getContentObjects()[1]!.id)
  expect(page.getContentObjects()[1]!.bounds).toEqual(explicit)
  expect(f.workers.every(worker => worker.terminated === 1 && worker.onmessage === null)).toBe(true)
})

test('async replay rejects a changed image before writing and releases the sequence for retry', async context => {
  const f = fixture(context.onTestFinished), page = f.pdf.getPageById(f.pageId)!
  expect(f.pdf.startRecording()).toBe(true)
  const add = page.addImage(png())
  f.reply(await f.next())
  await add
  const steps = f.pdf.stopRecording(), revision = f.pdf.getRevision()
  const attempt = f.pdf.runSequenceAsync(steps)
  f.reply(await f.next(), 13, 8)
  expect(await attempt).toMatchObject({ result: false, index: 0 })
  expect(f.pdf.getRevision()).toBe(revision)
  const retry = f.pdf.runSequenceAsync(steps)
  f.reply(await f.next())
  expect(await retry).toEqual({ result: true, index: -1 })
  expect(page.getContentObjects()).toHaveLength(2)
})

test('replaying an image replacement uses the retained asset on the new object only', async context => {
  const f = fixture(context.onTestFinished), page = f.pdf.getPageById(f.pageId)!
  expect(f.pdf.startRecording()).toBe(true)
  const insert = page.addImage(png())
  f.reply(await f.next())
  const id = (await insert)!
  const replace = page.replaceImage(id, png())
  f.reply(await f.next(), 8, 12)
  expect(await replace).toBe(true)
  const steps = f.pdf.stopRecording(), original = page.getContentObjects()[0]!
  expect(steps[1]?.params).toMatchObject({ id, replacementAssetId: original.image!.assetId })
  const workers = f.workers.length
  expect(f.pdf.runSequence(steps)).toEqual({ result: true, index: -1 })
  const copy = page.getContentObjects().find(item => item.id !== id)!
  expect(copy.image).toEqual(original.image)
  expect(f.workers).toHaveLength(workers)
  expect(f.pdf.undo()).toBe(true)
  expect(page.getContentObjects().find(item => item.id === copy.id)?.image).toMatchObject({ width: 12, height: 8 })
  expect(page.getContentObjects().find(item => item.id === id)?.image).toEqual(original.image)
})

test('the typed image Facade reads a URL once and retains opacity during replacement', async context => {
  const f = fixture(context.onTestFinished), page = f.pdf.getPageById(f.pageId)!
  const expected = png(), fetch = vi.spyOn(globalThis, 'fetch').mockImplementationOnce(async () =>
    new Response(await expected.arrayBuffer(), { headers: { 'Content-Type': 'application/octet-stream' } }))
  try {
    const adding = page.insertImageAsync('https://example.test/figure.png', { opacity: .375 })
    const inspected = await f.next()
    expect(inspected.request).toMatchObject({ type: 'inspectImage', format: 'png' })
    expect(fetch).toHaveBeenCalledTimes(1)
    f.reply(inspected)
    const image = await adding
    expect(page.getImages().map(item => item.getId())).toEqual([image.getId()])
    expect(image.getOpacity()).toBe(.375)
    expect(image.getCrop()).toBeNull()
    const revision = f.pdf.getRevision()
    image.setOpacity(0)
    expect(f.pdf.getRevision()).toBe(revision + 1)
    const replacing = image.replaceSource(png()), replacement = await f.next()
    f.reply(replacement, 8, 12)
    await replacing
    expect(image.getData().image).toMatchObject({ width: 8, height: 12, opacity: 0 })
    expect(() => image.setOpacity(1.01)).toThrow(RangeError)
  } finally { fetch.mockRestore() }
})

test('the stable image command supports the configured default frame', async context => {
  const f = fixture(context.onTestFinished), operation = f.studio.executeCommand(PDF_COMMANDS.addImage,
    { unitId: f.pdf.getId(), pageId: f.pageId, file: png(), options: { maxPageRatio: .3 } }), request = await f.next()
  f.reply(request, 800, 400)
  expect(await operation).toBe(f.pdf.getContentObjects(f.pageId)[0]!.id)
  expect(f.pdf.getContentObjects(f.pageId)[0]!.bounds).toEqual(pdfDefaultImageInsertionBounds(geometry, { width: 800, height: 400 }, .3))
})

test.for([
  ['avif', new Uint8Array([0, 0, 0, 24, 102, 116, 121, 112, 97, 118, 105, 102, 0, 0, 0, 0, 97, 118, 105, 102, 109, 105, 102, 49])],
  ['bmp', new Uint8Array([66, 77])], ['gif', new Uint8Array([71, 73, 70, 56, 57, 97])],
  ['webp', new Uint8Array([82, 73, 70, 70, 20, 0, 0, 0, 87, 69, 66, 80])],
] as const)('the Facade retains original %s media and delegates decoding to the same Worker', async ([format, bytes], context) => {
  const f = fixture(context.onTestFinished), file = new Blob([bytes], { type: 'application/octet-stream' })
  const operation = f.pdf.addImage(f.pageId, file), entry = await f.next()
  expect(entry.request).toMatchObject({ type: 'inspectImage', format })
  expect(entry.request.source).toBe(file)
  f.reply(entry)
  expect(await operation).toBe(f.pdf.getContentObjects(f.pageId)[0]!.id)
  expect(f.pdf.save().imageAssets?.[0]).toMatchObject({ format, blob: file })
  expect(f.pdf.save().imageAssets?.[0]?.blob).toBe(file)
  expect(f.pdf.undo()).toBe(true)
  expect(f.pdf.save().imageAssets ?? []).toHaveLength(0)
  expect(f.pdf.redo()).toBe(true)
  expect(f.pdf.save().imageAssets?.[0]?.blob).toBe(file)
})

test('a cancelled Before leaves the image and resource history empty and can be retried', async context => {
  const f = fixture(context.onTestFinished), initial = f.pdf.getRevision()
  const veto = f.studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === PDF_COMMANDS.addImage) event.cancel = true })
  context.onTestFinished(() => veto.dispose())
  expect(await f.pdf.addImage(f.pageId, png())).toBeNull()
  expect(f.workers).toHaveLength(0)
  expect(f.pdf.getRevision()).toBe(initial)
  expect(f.pdf.save().imageAssets ?? []).toHaveLength(0)
})

test.for(['page', 'file', 'bounds', 'options'] as const)('Before cannot rewrite the original image %s', async (change, context) => {
  const f = fixture(context.onTestFinished), bounds = [.1, .2, .5, .6], options: PdfImageInsertOptions = { maxPageRatio: .5 }
  const before = f.studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id !== PDF_COMMANDS.addImage) return
    const params = event.params as Record<string, unknown>
    if (change === 'page') params.pageId = 'another-page'
    else if (change === 'file') params.file = png()
    else if (change === 'bounds') bounds[0] = .2
    else options.maxPageRatio = .4
  })
  context.onTestFinished(() => before.dispose())
  await expect(f.pdf.addImage(f.pageId, png(), bounds as [number, number, number, number], options)).rejects.toMatchObject({ name: 'AbortError' })
  expect(f.workers).toHaveLength(0)
  expect(f.pdf.getContentObjects(f.pageId)).toHaveLength(0)
  expect(f.pdf.save().imageAssets ?? []).toHaveLength(0)
})

test.for(['cancel', 'revision', 'close', 'permission', 'user', 'lock', 'options'] as const)('a pending image rechecks %s before publishing', async (change, context) => {
  const f = fixture(context.onTestFinished), initial = f.pdf.getRevision(), controller = new AbortController()
  const options: PdfImageInsertOptions = { signal: controller.signal, maxPageRatio: .5 }
  const operation = f.pdf.addImage(f.pageId, png(), undefined, options), rejected = expect(operation).rejects.toThrow()
  const request = await f.next(), late = request.worker.onmessage!
  if (change === 'cancel') controller.abort()
  else if (change === 'revision') f.pdf.insertPage(1)
  else if (change === 'close') f.units.close(f.pdf.getId())
  else if (change === 'permission') {
    const permission = f.units.providePermission(f.pdf.getId(), ({ action }) => action !== 'edit')
    context.onTestFinished(() => permission.dispose())
  }
  else if (change === 'user') Object.defineProperty(f.studio, 'currentUserId', { configurable: true, value: 'another-author' })
  else if (change === 'lock') {
    const lock = f.studio.acquireCommandLock([PDF_COMMANDS.addImage], { id: 'image-lock', message: 'Image locked' }, { unitId: f.pdf.getId() })
    context.onTestFinished(() => lock.dispose())
  } else options.maxPageRatio = .4
  late({ data: { context: request.request.context, metrics, width: 12, height: 8 } } as MessageEvent)
  await rejected
  expect(request.worker.terminated).toBe(1)
  if (change !== 'close') {
    expect(f.pdf.getRevision()).toBe(initial + (change === 'revision' ? 1 : 0))
    expect(f.pdf.getContentObjects(f.pageId)).toHaveLength(0)
    expect(f.pdf.save().imageAssets ?? []).toHaveLength(0)
  }
})

test('crop gestures preserve the opposite corner, respect ratios, and stop at the source edges', () => {
  const center = fitPdfImageCropRatio(PDF_FULL_IMAGE, .5)
  expect(center).toEqual([.25, 0, .75, 1])
  expect(movePdfImageCrop(center, 'move', -3, 2)).toEqual([0, 0, .5, 1])
  expect(movePdfImageCrop(center, 'nw', 0, .25, .5)).toEqual([.375, .25, .75, 1])
  expect(movePdfImageCrop(center, 'se', 1, 1, .5)).toEqual(center)
  expect(movePdfImageCrop(PDF_FULL_IMAGE, 'ne', -2, 2)).toEqual([0, .99, .01, 1])
  expect(movePdfImageCrop(PDF_FULL_IMAGE, 'sw', 0, -.5, 1)).toEqual([.5, 0, 1, .5])
  expect(() => fitPdfImageCropRatio(center, 0)).toThrow(RangeError)
})

test('frame crop is one reversible edit, keeps image scale, and survives page rotation and reflection', async context => {
  const f = fixture(context.onTestFinished), page = f.pdf.getPageById(f.pageId)!
  const inserting = page.insertImageAsync(png(), { bounds: [.25, .25, .75, .75], opacity: .6 })
  f.reply(await f.next())
  const image = await inserting, assetId = image.getAssetId()
  const original = pdfImageFrameAspect(page.getGeometry(), image.getData())
  const revision = f.pdf.getRevision()
  image.cropFrame([.5, 0, 1, 1])
  expect(image.getData()).toMatchObject({ bounds: [.5, .25, .75, .75], image: { assetId, opacity: .6, crop: [.5, 0, 1, 1] } })
  expect(pdfImageFrameAspect(page.getGeometry(), image.getData())).toBeCloseTo(original)
  image.cropFrame([.5, 0, 1, 1])
  expect(f.pdf.getRevision()).toBe(revision + 1)
  expect(f.pdf.undo()).toBe(true)
  expect(image.getCrop()).toBeNull()
  expect(image.getData().bounds).toEqual([.25, .25, .75, .75])
  expect(f.pdf.redo()).toBe(true)
  page.rotate(90)
  expect(image.getData().bounds).toEqual([.25, .5, .75, .75])
  image.cropFrame(null)
  page.updateContentObject(image.getId(), { flipX: true, flipY: true })
  image.cropFrame([.5, .5, 1, 1])
  expect(image.getData().bounds).toEqual([.5, .25, .75, .5])
  expect(image.getAssetId()).toBe(assetId)
})

test('crop rejects stale assets and revisions, blocked updates, reentrant selection changes and rewritten edges', async context => {
  const f = fixture(context.onTestFinished), page = f.pdf.getPageById(f.pageId)!
  const inserting = page.insertImageAsync(png())
  f.reply(await f.next())
  const image = await inserting, id = image.getId(), asset = image.getAssetId(), revision = f.pdf.getRevision()
  const edges: [number, number, number, number] = [.1, .1, .7, .8]
  expect(page.cropImage(id, 'former-asset', edges)).toBe(false)
  expect(page.cropImage(id, asset, edges, revision - 1)).toBe(false)
  expect(() => image.cropFrame([.7, 0, .1, 1])).toThrow(RangeError)
  const lock = f.studio.acquireCommandLock([PDF_COMMANDS.updateContentObject], { id: 'image-locked', message: 'locked' }, { unitId: f.pdf.getId() })
  try { expect(page.cropImage(id, asset, edges)).toBe(false) } finally { lock.dispose() }
  let current = true
  const before = f.studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id !== PDF_COMMANDS.cropImage) return
    if (current) current = false
    else edges[0] = .2
  })
  context.onTestFinished(() => before.dispose())
  expect(() => f.pdf.cropImage(f.pageId, id, asset, edges, revision, () => current)).toThrow()
  expect(() => image.cropFrame(edges)).toThrow()
  expect(f.pdf.getRevision()).toBe(revision)
  expect(image.getCrop()).toBeNull()
})


test('detached builders insert at a point frame and layer, and retain the inspected source and crop under copy permission', async context => {
  const f = fixture(context.onTestFinished), page = f.pdf.getPageById(f.pageId)!
  const base = page.insertImageAsync(png(), { id: 'base' })
  f.reply(await f.next())
  expect((await base).getTransform()).toMatchObject({ left: 0, top: 0, width: 288, height: 162 })
  const file = png(), points = { left: 25, top: 0, right: 75, bottom: 75 }
  const builder = page.newImage('overlay').setSource(file).setAbsolutePosition(50, 75).setSize(100, 150)
    .setRotation(30).setFlip(true, true).setOpacity(.25).setCrop(points)
  const info = builder.build()
  builder.setOpacity(1).setAbsolutePosition(0, 0)
  const adding = page.insertImage(info, 0)
  f.reply(await f.next())
  const image = await adding
  expect(page.getImages().map(candidate => candidate.getId())).toEqual(['overlay', 'base'])
  expect(image.getTransform()).toEqual(info.element.transform)
  expect(image.getCrop()).toEqual([.25, 0, .75, .5])
  expect(image.getCropPoints()).toEqual(points)
  expect(image.getOpacity()).toBe(.25)
  expect(await image.getSource()).toBe(file)
  expect((await page.newImage(image)).build()).toEqual(info)
  await expect(page.insertImage(info)).rejects.toThrow(/duplicate/)
  await expect(page.insertImage({ ...info, pageId: 'another' })).rejects.toThrow(/different page/)
  await expect(page.insertImageAsync(file, { index: 3 })).rejects.toThrow(/index/)
  await expect(page.insertImageAsync(file, { bounds: [0, 0, 1, 1], left: 5 })).rejects.toThrow(/combine/)
  expect(f.workers).toHaveLength(2)
  const lock = f.units.providePermission(f.pdf.getId(), ({ action }) => action !== 'copy')
  try { await expect(image.toBuilder()).rejects.toThrow() } finally { lock.dispose() }
  expect(f.pdf.undo()).toBe(true)
  expect(page.getImages().map(candidate => candidate.getId())).toEqual(['base'])
  expect(f.pdf.redo()).toBe(true)
  expect(image.getCropPoints()).toEqual(points)
})

test('image replacement supports bounded data and remote sources and cancels in-flight work without publishing', async context => {
  const f = fixture(context.onTestFinished), page = f.pdf.getPageById(f.pageId)!
  const adding = page.insertImageAsync('data:image/png;base64,iVBORw0KGgo=', { width: 100, height: 150, opacity: .3 })
  f.reply(await f.next())
  const image = await adding, before = image.getAssetId(), revision = f.pdf.getRevision()
  await expect(image.setSource('data:text/plain;base64,YQ==')).rejects.toThrow(/data URL/)
  await expect(image.setSource('data:image/png;base64,iVBORw0KGgo=', { budget: { maxInputBytes: 4 } })).rejects.toThrow()
  const remote = vi.spyOn(globalThis, 'fetch').mockImplementation(async () => new Response(png()))
  try {
    const abort = new AbortController(), url = 'https://example.test/replacement.png'
    const replacing = image.setSource(url, { signal: abort.signal })
    const pending = await f.next()
    abort.abort()
    await expect(replacing).rejects.toThrow()
    expect(pending.worker.terminated).toBe(1)
    expect(image.getAssetId()).toBe(before)
    expect(f.pdf.getRevision()).toBe(revision)
    const retry = image.replaceSource(url)
    f.reply(await f.next(), 15, 14)
    expect(await retry).toBe(image)
    expect(image.getData().image).toMatchObject({ width: 15, height: 14, opacity: .3 })
    expect(f.pdf.undo()).toBe(true)
    expect(image.getAssetId()).toBe(before)
  } finally { remote.mockRestore() }
})

test('image crops reject unrepresentable ratios and non-numeric point input', () => {
  expect(() => fitPdfImageCropRatio(PDF_FULL_IMAGE, Number.MAX_VALUE)).toThrow(RangeError)
  expect(() => fitPdfImageCropRatio(PDF_FULL_IMAGE, Number.MIN_VALUE)).toThrow(RangeError)
  expect(() => movePdfImageCrop([.25, .5, .1, 1], 'move', .1, .1)).toThrow(RangeError)
  expect(() => pdfImageCropFractions({ left: '0' as unknown as number, top: 0, right: 1, bottom: 1 }, 1, 1)).toThrow(RangeError)
})

test('source type inference, UUID resolution and embedded bytes survive a detached builder and undo', async context => {
  const f = fixture(context.onTestFinished), page = f.pdf.getPageById(f.pageId)!
  const source = 'host-private-resource', blob = png(), calls: PdfImageResolveRequest[] = []
  const service = f.studio.provideService(OFFICE_PLATFORM_SERVICES.pdfImageResolver, async request => {
    calls.push(request)
    return blob
  })
  const builder = page.newImage('host-image').setSize(120, 80)
  expect(builder.setSource('https://example.test/logo').build().element.imageSourceType).toBe('URL')
  expect(builder.setSource('iVBORw0K Ggo=').build().element.imageSourceType).toBe('BASE64')
  expect(builder.setSource('logo', 'UUID').build().element.imageSourceType).toBe('UUID')
  expect(builder.setSource(blob).build().element.imageSourceType).toBeUndefined()
  const info = builder.setSource(source).build()
  const adding = page.insertImage(info)
  f.reply(await f.next())
  const image = await adding
  expect(calls).toHaveLength(1)
  expect(calls[0]).toMatchObject({ unitId: f.pdf.getId(), pageId: page.id, source })
  expect(image.getImageSourceType()).toBe(PdfImageSourceTypes.UUID)
  expect(JSON.stringify(f.pdf.save())).not.toContain(source)
  service.dispose()
  expect(await image.getSource()).toBe(blob)
  expect((await image.toBuilder()).build().element).toMatchObject({ source: blob, imageSourceType: 'UUID' })
  const replace = image.setSource('iVBORw0K Ggo=', 'BASE64')
  f.reply(await f.next())
  await replace
  expect(image.getImageSourceType()).toBe('BASE64')
  expect(f.pdf.undo()).toBe(true)
  expect(image.getImageSourceType()).toBe('UUID')
  expect(await image.getSource()).toBe(blob)
  await expect(image.setSource(source)).rejects.toThrow(/resolver/)
})
test('UUID resolution checks edit rights and image budgets and rejects a provider removed before fulfillment', async context => {
  const f = fixture(context.onTestFinished), page = f.pdf.getPageById(f.pageId)!, revision = f.pdf.getRevision()
  let start!: (request: PdfImageResolveRequest) => void
  const started = new Promise<PdfImageResolveRequest>(resolve => { start = resolve })
  const resolve = vi.fn((request: PdfImageResolveRequest) => {
    start(request)
    return new Promise<Blob>(() => {})
  })
  const registration = f.studio.provideService(OFFICE_PLATFORM_SERVICES.pdfImageResolver, resolve)
  const deny = f.units.providePermission(f.pdf.getId(), ({ action }) => action !== 'edit')
  try { await expect(page.insertImageAsync('asset-id')).rejects.toThrow() } finally { deny.dispose() }
  expect(resolve).not.toHaveBeenCalled()
  const pending = page.insertImageAsync('asset-id')
  const request = await started
  registration.dispose()
  await expect(pending).rejects.toMatchObject({ name: 'AbortError' })
  expect(request.signal.aborted).toBe(true)
  const small = f.studio.provideService(OFFICE_PLATFORM_SERVICES.pdfImageResolver, async () => png())
  try { await expect(page.insertImageAsync('asset-id', { budget: { maxInputBytes: 4 } })).rejects.toThrow() }
  finally { small.dispose() }
  expect(f.workers).toHaveLength(0)
  expect(f.pdf.getRevision()).toBe(revision)
  expect(f.pdf.canUndo()).toBe(false)
})

test('unloading a UUID resolver during Worker inspection invalidates the pending publication', async context => {
  const f = fixture(context.onTestFinished), page = f.pdf.getPageById(f.pageId)!
  const service = f.studio.provideService(OFFICE_PLATFORM_SERVICES.pdfImageResolver, async () => png())
  const pending = page.insertImageAsync('asset-id')
  const job = await f.next()
  service.dispose()
  f.reply(job)
  await expect(pending).rejects.toThrow()
  expect(page.getImages()).toHaveLength(0)
  expect(f.pdf.save().imageAssets ?? []).toHaveLength(0)
})
