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
