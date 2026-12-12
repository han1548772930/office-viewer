import { expect, test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { PDF_COMMANDS, pdfUnitsFor } from '../src/api/pdf-facade.ts'
import { OFFICE_PLATFORM_SERVICES } from '../src/api/office-platform-services.ts'
import { workbenchMenuRegistryFor } from '../src/platform/ribbon/workbench-menu-registry.ts'

const rotate = { id: PDF_COMMANDS.changePages, params: { change: { type: 'rotate', pageId: 'page-1', degrees: 90 } } } as const
const link = { id: PDF_COMMANDS.addLink, params: { pageId: 'page-1', rectangle: { x: .12, y: .12, width: .10, height: .10 },
  target: { kind: 'page', pageId: 'page-1' } } } as const

test('PDF sequence stops on a locked command and keeps each accepted step in unit history', ({ onTestFinished }) => {
  const studio = new OfficeStudio(), units = pdfUnitsFor(studio), pdf = units.create(), other = units.create()
  onTestFinished(() => studio.dispose())
  const lock = studio.acquireCommandLock([link.id], { id: 'link', message: 'locked' }, { unitId: pdf.getId() })
  expect(pdf.getExtensionCapabilities().commands[link.id]).toBe(false)
  expect(other.getExtensionCapabilities().commands[link.id]).toBe(true)
  expect(pdf.runSequence([rotate, link, rotate])).toMatchObject({ result: false, index: 1 })
  expect(pdf.getPages()[0]!.rotation).toBe(90)
  expect(other.getPages()[0]!.rotation).toBe(0)
  expect(pdf.undo()).toBe(true)
  lock.dispose()
  expect(pdf.runSequence([link, rotate])).toEqual({ result: true, index: -1 })
  expect(pdf.undo()).toBe(true)
  expect(pdf.getLinks('page-1')).toHaveLength(1)
  expect(pdf.undo()).toBe(true)
  expect(pdf.getLinks('page-1')).toHaveLength(0)
})

test('PDF sequence rejects invalid envelopes before applying the first step and rechecks permissions', ({ onTestFinished }) => {
  const studio = new OfficeStudio(), units = pdfUnitsFor(studio), pdf = units.create()
  onTestFinished(() => studio.dispose())
  for (const invalid of [{ ...rotate, params: { ...rotate.params, unitId: 'other' } }, { id: PDF_COMMANDS.runSequence, params: {} },
    { id: PDF_COMMANDS.submitForm, params: {} }, { id: 'plugin.command.action', params: {} }]) {
    expect(() => studio.executeCommandSync(PDF_COMMANDS.runSequence, { unitId: pdf.getId(), steps: [rotate, invalid] })).toThrow()
  }
  expect(() => pdf.runSequence(new Array(3))).toThrow()
  const permission = units.providePermission(pdf.getId(), grant => grant.operation !== 'assemble')
  expect(pdf.runSequence([rotate])).toMatchObject({ result: false, index: 0 })
  expect(pdf.canUndo()).toBe(false)
  permission.dispose()
  const binding = units.workbench.bind(pdf.getId(), { current: () => true, focused: () => true, capture: () => () => true,
    run: () => false, prepareSequence: () => false })
  expect(pdf.runSequence([rotate])).toEqual({ result: false, index: -1 })
  binding.dispose()
  expect(pdf.runSequence([rotate]).result).toBe(true)
})

test('PDF plugin menu owns pending invocations and exposes only current providers', async ({ onTestFinished }) => {
  const studio = new OfficeStudio(), pdf = pdfUnitsFor(studio).create(), menus = workbenchMenuRegistryFor(studio)
  onTestFinished(() => studio.dispose())
  const path = ['ribbon.start', 'ribbon.start.pdf-history'], itemIds = ['pdf-test-sequence']
  const registration = await studio.registerPlugin({ id: 'pdf-sequence-example', install(context) {
    context.provide(OFFICE_PLATFORM_SERVICES.pdfFormSubmission, { formats: ['xfdf'], async submit() { return {} } })
    context.createMenu({ id: itemIds[0]!, title: 'Rotate', action: PDF_COMMANDS.runSequence, params: { steps: [rotate] } }).appendTo(path)
  } })
  expect(pdf.getExtensionCapabilities().services).toMatchObject({ formSubmission: 'host', formats: ['xfdf'] })
  expect(await menus.execute({ path, itemIds }, pdf.getId())).toMatchObject({ result: true })
  const pending = menus.execute({ path, itemIds }, pdf.getId())
  registration.dispose()
  await expect(pending).rejects.toThrow()
  expect(pdf.getPages()[0]!.rotation).toBe(90)
  expect(pdf.getExtensionCapabilities().services.formSubmission).toBe('browser')
  expect(pdf.getExtensionCapabilities().plugins).not.toContain('pdf-sequence-example')
})


test('unloading a PDF menu during a step leaves earlier history intact and cancels the pending write', async ({ onTestFinished }) => {
  const studio = new OfficeStudio(), units = pdfUnitsFor(studio), pdf = units.create(), menus = workbenchMenuRegistryFor(studio)
  onTestFinished(() => studio.dispose())
  const path = ['ribbon.start', 'ribbon.start.pdf-history'], itemIds = ['pdf-menu-owner']
  const owner = await studio.registerPlugin({ id: 'pdf-menu-owner', install(context) {
    context.createMenu({ id: itemIds[0]!, title: 'Rotate and link', action: PDF_COMMANDS.runSequence, params: { steps: [rotate, link, rotate] } }).appendTo(path)
  } })
  studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === link.id) owner.dispose() })
  expect(await menus.execute({ path, itemIds }, pdf.getId())).toMatchObject({ result: false, index: 1 })
  expect(pdf.getLinks('page-1')).toHaveLength(0)
  expect(pdf.getPages()[0]!.rotation).toBe(90)
  expect(pdf.undo()).toBe(true)
  expect(pdf.canUndo()).toBe(false)
})

test('a PDF sequence is stopped by a lock acquired during publication and by explicit undefined injection', ({ onTestFinished }) => {
  const studio = new OfficeStudio(), units = pdfUnitsFor(studio), pdf = units.create()
  onTestFinished(() => studio.dispose())
  const mutate = studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === PDF_COMMANDS.runSequence) {
      const request = event.params as { steps: { params: { change: object } }[] }
      Object.assign(request.steps[0]!.params.change, { unexpected: undefined })
    }
  })
  expect(() => pdf.runSequence([rotate])).toThrow()
  mutate.dispose()
  const guard = units.captureSynchronizedUnit(pdf.getId()).guardWrite(() => {
    studio.acquireCommandLock([PDF_COMMANDS.runSequence], { id: 'held', message: 'paused' }, { unitId: pdf.getId() })
  })
  expect(pdf.runSequence([rotate])).toMatchObject({ result: false, index: 0 })
  expect(pdf.canUndo()).toBe(false)
  guard.dispose()
})

test('painted bounds use the page command and stop before starting a worker on cancellation or a command lock', async ({ onTestFinished }) => {
  const studio = new OfficeStudio(), pdf = pdfUnitsFor(studio).create(), page = pdf.getPageByIndex(0)!
  onTestFinished(() => studio.dispose())
  const cancel = studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === PDF_COMMANDS.paintedBounds) event.cancel = true
  })
  await expect(page.getPaintedBounds()).rejects.toMatchObject({ name: 'AbortError' })
  cancel.dispose()
  studio.acquireCommandLock([PDF_COMMANDS.paintedBounds], { id: 'locked', message: 'disabled' }, { unitId: pdf.getId() })
  await expect(page.getPaintedBounds()).rejects.toThrow()
  expect(pdf.canUndo()).toBe(false)
})


test('recording remaps new pages, link destinations and object edits without moving the original', ({ onTestFinished }) => {
  const studio = new OfficeStudio(), units = pdfUnitsFor(studio), pdf = units.create(), other = units.create()
  onTestFinished(() => studio.dispose())
  expect(studio.pdfCommandRecording).toBe(false)
  expect(pdf.startRecording()).toBe(true)
  expect(pdf.startRecording()).toBe(false)
  expect(() => pdf.runSequence([rotate])).toThrow()
  expect(other.changePages(rotate.params.change)).toBe(true)
  const inserted = pdf.insertPage(1)!
  const id = pdf.addLink('page-1', link.params.rectangle, { kind: 'page', pageId: inserted.getId() })!
  expect(pdf.moveLink('page-1', id, .4, .5)).toBe(true)
  expect(inserted.rotate(90)).toBe(true)
  const steps = pdf.stopRecording()
  expect(steps).toHaveLength(4)
  expect(steps[0]!.resultId).toBe(inserted.getId())
  expect(steps[1]!.resultId).toBe(id)
  expect(pdf.moveLink('page-1', id, .2, .3)).toBe(true)
  expect(pdf.runSequence(steps)).toEqual({ result: true, index: -1 })
  const copy = pdf.getPageByIndex(1)!
  expect(copy.getId()).not.toBe(inserted.getId())
  expect(copy.getData().rotation).toBe(90)
  expect(inserted.getData().rotation).toBe(90)
  const links = pdf.getLinks('page-1')
  expect(links).toHaveLength(2)
  expect(links.find(entry => entry.id === id)!.rectangle.x).toBeCloseTo(.2)
  expect(links.find(entry => entry.id !== id)!.rectangle.y).toBeCloseTo(.5)
  expect(links.find(entry => entry.id !== id)!.target).toEqual({ kind: 'page', pageId: copy.getId() })
  expect(pdf.undo()).toBe(true)
  expect(copy.getData().rotation).toBe(0)
})

test('recordings end on unsupported commits, access changes, identity changes and close', ({ onTestFinished }) => {
  const studio = new OfficeStudio({ bindServerIdentityOnFirstLogin: true, pdfEditor: { commandRecording: true } })
  const units = pdfUnitsFor(studio), pdf = units.create(), id = pdf.getId()
  onTestFinished(() => studio.dispose())
  expect(studio.pdfCommandRecording).toBe(true)
  expect(pdf.startRecording()).toBe(true)
  expect(pdf.stopRecording()).toEqual([])
  expect(pdf.startRecording()).toBe(true)
  expect(pdf.changePages(rotate.params.change)).toBe(true)
  expect(pdf.undo()).toBe(true)
  expect(pdf.isRecording()).toBe(false)
  expect(() => pdf.stopRecording()).toThrow()
  expect(pdf.startRecording()).toBe(true)
  const restricted = units.providePermission(id, grant => grant.operation !== 'copy')
  expect(pdf.isRecording()).toBe(false)
  expect(() => pdf.startRecording()).toThrow()
  restricted.dispose()
  expect(pdf.startRecording()).toBe(true)
  expect(studio.bindAuthenticatedServerIdentity('reader-2')).toBe(true)
  expect(pdf.isRecording()).toBe(false)
  expect(pdf.startRecording()).toBe(true)
  expect(pdf.cancelRecording()).toBe(true)
  expect(pdf.cancelRecording()).toBe(false)
  expect(pdf.startRecording()).toBe(true)
  units.close(id)
  expect(units.create({ id }).isRecording()).toBe(false)
})

test('invalid recording aliases fail before publication and async replay stops at an intervening edit or cancellation', async ({ onTestFinished }) => {
  const studio = new OfficeStudio(), pdf = pdfUnitsFor(studio).create()
  onTestFinished(() => studio.dispose())
  expect(() => pdf.runSequence([rotate, { ...rotate, resultId: 'invalid' }])).toThrow()
  expect(() => pdf.runSequence([rotate, { ...link, resultId: 'a' }, { ...link, resultId: 'a' }])).toThrow()
  expect(pdf.canUndo()).toBe(false)
  for (const cancel of [false, true]) {
    const controller = new AbortController()
    const observer = studio.events.addEvent('CommandExecuted', event => {
      if (event.id === rotate.id) queueMicrotask(() => { if (cancel) controller.abort(); else pdf.undo() })
    })
    const result = await pdf.runSequenceAsync([rotate, link], { signal: controller.signal })
    observer.dispose()
    expect(result).toMatchObject({ result: false, index: 1 })
    expect(pdf.getLinks('page-1')).toHaveLength(0)
    expect(pdf.getPages()[0]!.rotation).toBe(cancel ? 90 : 0)
  }
  expect(await pdf.runSequenceAsync([link, rotate])).toEqual({ result: true, index: -1 })
})
