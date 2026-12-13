import { expect, test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { PDF_COMMANDS, pdfUnitsFor } from '../src/api/pdf-facade.ts'
import { pdfMarqueeObjects } from '../src/components/pdf/pdf-content-interaction.ts'
import { pdfSessionPasteObjects } from '../src/features/pdf/pdf-object-clipboard.ts'

test('marquee uses rotated screen extents, inclusive edges, layer order and additive deduplication', ({ onTestFinished }) => {
  const studio = new OfficeStudio(), page = pdfUnitsFor(studio).create().getPageByIndex(0)!
  onTestFinished(() => studio.dispose())
  const first = page.addContentObject({ kind: 'rectangle', bounds: [.1, .1, .2, .2] })!
  const second = page.addContentObject({ kind: 'ellipse', bounds: [.3, .4, .7, .6], angle: 90 })!
  page.addContentObject({ kind: 'rectangle', bounds: [.1, .1, .7, .6], locked: true })
  page.addContentObject({ kind: 'rectangle', bounds: [.1, .1, .7, .6], visible: false })
  const objects = page.getContentObjects()
  expect(pdfMarqueeObjects(objects, [.2, .1, .3, .2], 400, 400, false)).toEqual([first])
  expect(pdfMarqueeObjects(objects, [.49, .31, .51, .33], 400, 400, false)).toEqual([second])
  expect(pdfMarqueeObjects(objects, [.49, .31, .51, .33], 400, 400, true)).toEqual([])
  expect(pdfMarqueeObjects(objects, [.05, .05, .25, .25], 400, 400, true, [second, first, 'gone'])).toEqual([first, second])
})

test('copy, paste and cut preserve object spacing and commit once per batch, including undo/redo', async ({ onTestFinished }) => {
  const studio = new OfficeStudio(), pdf = pdfUnitsFor(studio).create(), page = pdf.getPageByIndex(0)!
  onTestFinished(() => studio.dispose())
  const a = page.addContentObject({ kind: 'text', bounds: [.1, .2, .3, .4], text: 'Hello' })!
  const b = page.addContentObject({ kind: 'ellipse', bounds: [.4, .3, .6, .5] })!
  const version = pdf.getRevision()
  const data = (await page.copyContentObjects([b, a, b]))!
  expect(data.map(item => item.object.kind)).toEqual(['text', 'ellipse'])
  const frame = page.getGeometry()
  const moved = pdfSessionPasteObjects({ sourceId: pdf.getId(), frame, data, userId: studio.currentUserId, marker: 'a',
    valid: () => true, lifetime: new AbortController(), pasted: 3, mirrored: false }, frame, [.5, .5])
  expect(moved[0]!.object.bounds[0]).toBeCloseTo(.25)
  expect(moved[1]!.object.bounds[0]).toBeCloseTo(.55)
  const ids = (await page.pasteContentObjects(moved))!
  expect(new Set([a, b, ...ids]).size).toBe(4)
  expect(pdf.getRevision()).toBe(version + 1)
  expect(page.removeContentObjects([a, 'missing'])).toBe(false)
  expect(page.removeContentObjects([a, b])).toBe(true)
  expect(pdf.getRevision()).toBe(version + 2)
  const order = () => page.getContentObjects().map(item => item.id)
  expect(order()).toEqual(ids)
  expect(pdf.undo()).toBe(true)
  expect(order()).toEqual([a, b, ...ids])
  expect(pdf.undo()).toBe(true)
  expect(order()).toEqual([a, b])
  expect(pdf.redo()).toBe(true)
  expect(order()).toEqual([a, b, ...ids])
})

test('a locked member, disabled dependency, abort or malformed last image leaves the document untouched', async ({ onTestFinished }) => {
  const studio = new OfficeStudio(), pdf = pdfUnitsFor(studio).create(), page = pdf.getPageByIndex(0)!
  onTestFinished(() => studio.dispose())
  const a = page.addContentObject({ kind: 'rectangle', bounds: [.1, .1, .3, .3] })!
  const b = page.addContentObject({ kind: 'ellipse', bounds: [.4, .4, .6, .6], locked: true })!
  const revision = pdf.getRevision(), data = (await page.copyContentObjects([a, b]))!
  expect(data).toHaveLength(2)
  expect(page.removeContentObjects([a, b])).toBe(false)
  const lock = studio.acquireCommandLock([PDF_COMMANDS.addContentObject, PDF_COMMANDS.removeContentObject],
    { id: 'policy', message: 'Locked' }, { unitId: pdf.getId() })
  expect(await page.pasteContentObjects(data)).toBeNull()
  expect(page.removeContentObjects([a])).toBe(false)
  lock.dispose()
  await expect(page.pasteContentObjects(data, { signal: AbortSignal.abort() })).rejects.toMatchObject({ name: 'AbortError' })
  await expect(page.pasteContentObjects([...data, { object: { kind: 'image', bounds: [.1, .2, .4, .5], image: {
    assetId: 'source', width: 10, height: 10, crop: [0, 0, 1, 1] } }, image: new Blob(['not a picture']) }])).rejects.toThrow()
  expect(pdf.getRevision()).toBe(revision)
  expect(page.getContentObjects().map(item => item.id)).toEqual([a, b])
})

test('clipboard callbacks retain identity and a listener cannot redirect a paste or swap the captured signal', async t => {
  const studio = new OfficeStudio(), pdf = pdfUnitsFor(studio).create(), page = pdf.getPageByIndex(0)!
  t.onTestFinished(() => studio.dispose())
  const id = page.addContentObject({ kind: 'rectangle', bounds: [.1, .1, .3, .3] })!
  const options = { signal: new AbortController().signal, onMetrics: () => {} }
  const data = (await page.copyContentObjects([id], options))!
  expect(data).toHaveLength(1)
  const revision = pdf.getRevision()
  studio.events.addEvent('BeforeCommandExecute', event => {
    const params = event.params as { options: typeof options; data: unknown }
    if (event.id === PDF_COMMANDS.copyContentObjects) params.options.signal = new AbortController().signal
    if (event.id === PDF_COMMANDS.pasteContentObjects) params.data = [{ object: { ...data[0]!.object, angle: 45 } }]
  })
  await expect(page.copyContentObjects([id], options)).rejects.toMatchObject({ name: 'AbortError' })
  await expect(page.pasteContentObjects(data, options)).rejects.toMatchObject({ name: 'AbortError' })
  expect(pdf.getRevision()).toBe(revision)
})


test('direct asynchronous commands cannot change clipboard content before dispatch', async t => {
  const studio = new OfficeStudio(), pdf = pdfUnitsFor(studio).create(), page = pdf.getPageByIndex(0)!
  t.onTestFinished(() => studio.dispose())
  const first = page.addContentObject({ kind: 'rectangle', bounds: [.1, .1, .3, .3] })!
  const second = page.addContentObject({ kind: 'ellipse', bounds: [.4, .4, .6, .6] })!
  const target = { unitId: pdf.getId(), pageId: page.getId() }, version = pdf.getRevision()
  const data = (await page.copyContentObjects([first, second]))!
  const copy = { ...target, ids: [first] }, paste = { ...target, data: [...data] }
  const copying = studio.executeCommand(PDF_COMMANDS.copyContentObjects, copy)
  copy.ids[0] = second
  await expect(copying).rejects.toMatchObject({ name: 'AbortError' })
  const pasting = studio.executeCommand(PDF_COMMANDS.pasteContentObjects, paste)
  paste.data.reverse()
  await expect(pasting).rejects.toMatchObject({ name: 'AbortError' })
  expect(pdf.getRevision()).toBe(version)
  await expect(studio.executeCommand(PDF_COMMANDS.pasteContentObjects, paste)).resolves.toHaveLength(2)
  expect(pdf.getRevision()).toBe(version + 1)
})
