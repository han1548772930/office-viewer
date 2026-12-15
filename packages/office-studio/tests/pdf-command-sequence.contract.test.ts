import { editPdfRecording } from '../src/features/pdf/pdf-command-sequence.ts'
import { expect, test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { PDF_COMMANDS, pdfUnitsFor } from '../src/api/pdf-facade.ts'
import { OFFICE_PLATFORM_SERVICES } from '../src/api/office-platform-services.ts'
import { workbenchMenuRegistryFor } from '../src/platform/ribbon/workbench-menu-registry.ts'

const rotate = { id: PDF_COMMANDS.changePages, params: { change: { type: 'rotate', pageId: 'page-1', degrees: 90 } } } as const
const link = { id: PDF_COMMANDS.addLink, params: { pageId: 'page-1', rectangle: { x: .12, y: .12, width: .10, height: .10 },
  target: { kind: 'page', pageId: 'page-1' } } } as const

test('recognition uses explicit live pages and requires an asynchronous sequence with copy permission', async ({ onTestFinished }) => {
  const studio = new OfficeStudio(), units = pdfUnitsFor(studio), pdf = units.create()
  onTestFinished(() => studio.dispose())
  const params = { pageIds: ['page-1'], dpi: 180, languages: ['eng'] }
  const ocr = { id: PDF_COMMANDS.recognizeText, params } as const
  let calls = 0
  studio.provideService(OFFICE_PLATFORM_SERVICES.pdfOcr, () => { calls++; throw new Error('unexpected OCR request') })
  expect(pdf.runSequence([rotate, ocr])).toEqual({ result: false, index: 1 })
  expect(pdf.getPages()[0]!.rotation).toBe(0)
  const remove = { id: PDF_COMMANDS.changePages, params: { change: { type: 'delete', pageId: 'page-1' } } } as const
  expect(() => editPdfRecording([remove, ocr], [0, 1])).toThrow(/删除/)
  for (const invalid of [{ pageIds: [] }, { pageIds: ['a', 'a'] }, { dpi: 401 }, { languages: [''] }]) {
    expect(() => editPdfRecording([{ ...ocr, params: { ...params, ...invalid } }], [0])).toThrow()
  }
  const denied = units.providePermission(pdf.getId(), context => context.operation !== 'copy')
  expect(pdf.getExtensionCapabilities().commands[ocr.id]).toBe(false)
  expect(await pdf.runSequenceAsync([ocr])).toMatchObject({ result: false, index: 0 })
  expect(calls).toBe(0)
  denied.dispose()
})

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


test('a recorded crop requires the matching object replacement first', () => {
  const image = { assetId: 'asset-2', width: 80, height: 100, crop: [0, 0, 1, 1] as const }
  const steps = [
    { id: PDF_COMMANDS.updateContentObject, params: { pageId: 'page-1', id: 'a', replacementAssetId: image.assetId, patch: { image } } },
    { id: PDF_COMMANDS.cropImage, params: { pageId: 'page-1', objectId: 'a', assetId: image.assetId, crop: [.1, 0, .9, 1] } },
  ] as const
  expect(() => editPdfRecording(steps, [1])).toThrow(/步骤|之前/)
  expect(() => editPdfRecording(steps, [1, 0])).toThrow(/之前/)
  expect(editPdfRecording(steps, [0, 1])).toEqual(steps)
  const next = { ...image, assetId: 'asset-3' }
  const later = { ...steps[0], params: { ...steps[0].params, replacementAssetId: next.assetId, patch: { image: next } } }
  const take = [...steps, later]
  expect(() => editPdfRecording(take, [0, 2, 1])).toThrow(/已被替换/)
  expect(editPdfRecording(take, [0, 1, 2])).toEqual(take)
  expect(editPdfRecording([...steps, { ...later, params: { ...later.params, id: 'b' } }], [0, 2, 1])).toHaveLength(3)
  expect(() => editPdfRecording([{ ...later, params: { ...later.params, patch: { image } } }], [0])).toThrow(/不一致/)
})

test('named links follow page order until explicitly retargeted to a fixed page', ({ onTestFinished }) => {
  const studio = new OfficeStudio(), pdf = pdfUnitsFor(studio).create()
  onTestFinished(() => studio.dispose())
  const end = pdf.insertPage(1)!
  expect(pdf.startRecording()).toBe(true)
  const id = pdf.addLink('page-1', link.params.rectangle, { kind: 'named', name: 'next' })!
  expect(pdf.stopRecording()[0]?.params).toMatchObject({ target: { kind: 'named', name: 'next' } })
  expect(pdf.followLink('page-1', id)).toEqual({ kind: 'page', pageId: end.getId() })
  expect(pdf.moveLink('page-1', id, .4, .5)).toBe(true)
  const middle = pdf.insertPage(1)!
  expect(pdf.getLinks('page-1')[0]).toMatchObject({ navigation: 'next', target: { pageId: middle.getId() } })
  expect(pdf.updateLink('page-1', id, { kind: 'page', pageId: middle.getId() })).toBe(true)
  pdf.insertPage(1)
  expect(pdf.getLinks('page-1')[0]?.navigation).toBeUndefined()
  expect(pdf.followLink('page-1', id)).toEqual({ kind: 'page', pageId: middle.getId() })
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
  expect(steps[0]!.params).toMatchObject({ change: { inheritFromPageId: 'page-1' } })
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


test('recorded replies and review changes attach to the copy even with explicit source identities', ({ onTestFinished }) => {
  const studio = new OfficeStudio(), pdf = pdfUnitsFor(studio).create()
  onTestFinished(() => studio.dispose())
  expect(pdf.startRecording()).toBe(true)
  const add = (id: string, parentId?: string) => studio.executeCommandSync(PDF_COMMANDS.addAnnotation, {
    unitId: pdf.getId(), pageId: 'page-1', insertion: { id },
    input: { kind: 'text', content: id, bounds: [.1, .1, .2, .2], ...(parentId && { parentId }) },
  })
  expect(add('note')).toBe('note')
  expect(add('reply', 'note')).toBe('reply')
  expect(pdf.addAnnotation('page-1', { kind: 'text', bounds: [.1, .1, .2, .2], parentId: 'note', reviewState: 'completed' })).toBeTruthy()
  const steps = pdf.stopRecording()
  expect(() => editPdfRecording(steps, [1, 0, 2])).toThrow(RangeError)
  expect(() => editPdfRecording(steps, [2])).toThrow(RangeError)
  expect(pdf.runSequence(editPdfRecording(steps, [0, 1, 2]))).toEqual({ result: true, index: -1 })
  const entries = pdf.getAnnotations('page-1')
  const copy = entries.find(entry => entry.content === 'note' && entry.id !== 'note')!
  expect(copy.id).not.toBe('note')
  expect(copy.resolved).toBe(true)
  expect(entries.find(entry => entry.content === 'reply' && entry.id !== 'reply')?.parentId).toBe(copy.id)
  expect(entries.find(entry => entry.id === 'reply')?.parentId).toBe('note')
})


test('recording edits retain page producers, link destinations and scoped link aliases', () => {
  const inserted = { id: PDF_COMMANDS.changePages, resultId: 'new', params: { change: { type: 'insert', index: 1, id: 'new' } } } as const
  const created = { ...link, resultId: 'new', params: { ...link.params, target: { kind: 'page', pageId: 'new' } } } as const
  const remove = { id: PDF_COMMANDS.removeLink, params: { pageId: 'page-1', linkId: 'new' } } as const
  const other = { ...remove, params: { pageId: 'page-2', linkId: 'new' } } as const
  const source = [inserted, created, remove, other, rotate] as const
  for (const order of [[], [1], [0, 2, 1], [0, 0], [5], [-1], [1.5]]) expect(() => editPdfRecording(source, order)).toThrow(RangeError)
  const changed = editPdfRecording(source, [4, 0, 1, 2])
  expect(changed).toEqual([rotate, inserted, created, remove])
  expect(changed[1]!.params).not.toBe(inserted.params)
  expect(editPdfRecording(source, [3])).toEqual([other])
  expect(source).toHaveLength(5)
})


test('recording edit rejects accessors before reading either input', () => {
  let reads = 0
  const fakeSteps = Object.defineProperty({}, 'length', { get() { reads++; return 1 } })
  expect(() => editPdfRecording(fakeSteps as never, [0])).toThrow(TypeError)
  const order = Object.defineProperty([0], '0', { get() { reads++; return 0 } })
  expect(() => editPdfRecording([rotate], order)).toThrow(TypeError)
  expect(reads).toBe(0)
})


test('parameter edits target original indexes, isolate aliases and replay in ordinary async history', async ({ onTestFinished }) => {
  const studio = new OfficeStudio(), pdf = pdfUnitsFor(studio).create()
  onTestFinished(() => studio.dispose())
  const note = { id: PDF_COMMANDS.addAnnotation, resultId: 'original-note', params: { pageId: 'page-1',
    input: { kind: 'text', bounds: [.1, .1, .2, .2], content: 'source' } } } as const
  const uri = { ...link, params: { ...link.params, target: { kind: 'uri', url: 'https://example.org/' } } } as const
  const edited = editPdfRecording([rotate, rotate, note, uri], [1, 0, 3, 2], [
    { index: 0, field: 'degrees', value: 180 }, { index: 2, field: 'content', value: '修改后' }, { index: 3, field: 'url', value: 'https://example.net' },
  ])
  expect(edited[0]).toEqual(rotate)
  expect(edited[1]).toMatchObject({ params: { change: { degrees: 180 } } })
  expect(edited[2]).toMatchObject({ params: { target: { url: 'https://example.net/' } } })
  expect(note.params.input.content).toBe('source')
  expect(pdf.canUndo()).toBe(false)
  expect(await pdf.runSequenceAsync(edited)).toEqual({ result: true, index: -1 })
  expect(pdf.getPages()[0]!.rotation).toBe(270)
  expect(pdf.getAnnotations('page-1')[0]!.content).toBe('修改后')
  expect(pdf.undo()).toBe(true)
  expect(pdf.getAnnotations('page-1')).toHaveLength(0)
  expect(pdf.getLinks('page-1')).toHaveLength(1)
})

test('editing form text and page numbers retains targets and rejects invalid, foreign, duplicate and removed parameters', () => {
  const steps = [{ id: PDF_COMMANDS.setFormFieldValue, params: { fieldId: 'name', value: { kind: 'text', text: 'initial' } } },
    { id: PDF_COMMANDS.pageNumbers, params: { change: { type: 'apply', pageIds: ['page-1', 'page-2'],
      settings: { start: 1, format: 'decimal', position: 'footer-center', fontSize: 11 } } } }, rotate, link] as const
  const edits = [{ index: 0, field: 'text', value: '姓名' }, { index: 1, field: 'start', value: 15 }] as const
  expect(editPdfRecording(steps, [1, 0], edits)).toMatchObject([{ params: { change: { settings: { start: 15 } } } },
    { params: { fieldId: 'name', value: { kind: 'text', text: '姓名' } } }])
  for (const invalid of [[edits[0], edits[0]], [{ ...edits[1], value: Number.MAX_SAFE_INTEGER }], [{ ...edits[0], fieldId: 'foreign' }],
    [{ index: 2, field: 'degrees', value: 45 }], [{ index: 3, field: 'url', value: 'https://example.org' }]]) {
    expect(() => editPdfRecording(steps, [0, 1, 2, 3], invalid as never)).toThrow()
  }
  expect(() => editPdfRecording(steps, [0], edits)).toThrow()
  let reads = 0
  const accessor = Object.defineProperty({ index: 0, field: 'text' }, 'value', { get() { reads++; return 'ignored' } })
  expect(() => editPdfRecording(steps, [0], [accessor] as never)).toThrow(TypeError)
  expect(reads).toBe(0)
})


test('recorded choices, native button names and plain text preserve identities and isolate input arrays', ({ onTestFinished }) => {
  const studio = new OfficeStudio(), pdf = pdfUnitsFor(studio).create()
  onTestFinished(() => studio.dispose())
  const steps = [
    { id: PDF_COMMANDS.setFormFieldValue, params: { fieldId: 'check', value: { kind: 'button', name: 'Approved' } } },
    { id: PDF_COMMANDS.setFormFieldValue, params: { fieldId: 'list', value: { kind: 'choice', values: ['a'] } } },
    { id: PDF_COMMANDS.addContentObject, resultId: 'initial', params: { pageId: 'page-1', input: { kind: 'text', text: 'old', bold: true, bounds: [.1, .1, .3, .4] } } },
  ] as const
  const values = ['b', 'c']
  const edited = editPdfRecording(steps, [1, 0, 2], [{ index: 0, field: 'button', value: null }, { index: 1, field: 'choice', value: values },
    { index: 2, field: 'objectText', value: '新内容' }])
  values[0] = 'outside'
  expect(edited).toMatchObject([{ params: { fieldId: 'list', value: { kind: 'choice', values: ['b', 'c'] } } },
    { params: { fieldId: 'check', value: { kind: 'button', name: null } } }, { resultId: 'initial', params: { input: { text: '新内容', bold: true } } }])
  expect(pdf.runSequence(edited.slice(2))).toEqual({ result: true, index: -1 })
  expect(pdf.getContentObjects('page-1')[0]).toMatchObject({ text: '新内容', bold: true })
  expect(pdf.undo()).toBe(true)
  expect(pdf.getContentObjects('page-1')).toEqual([])
  for (const edit of [{ index: 0, field: 'button', value: '' }, { index: 1, field: 'choice', value: ['a', 'a'] },
    { index: 0, field: 'choice', value: [] }, { index: 2, field: 'objectText', value: '大'.repeat(22000) }]) {
    expect(() => editPdfRecording(steps, [0, 1, 2], [edit] as never)).toThrow()
  }
  for (const extra of [{ body: { kind: 'paragraph' } }, { wordArt: {} }, { kind: 'image' }]) {
    const step = { ...steps[2], params: { ...steps[2].params, input: { ...steps[2].params.input, ...extra } } }
    expect(() => editPdfRecording([step] as never, [0], [{ index: 0, field: 'objectText', value: 'new' }])).toThrow()
  }
})


test('an existing link needs an explicit, current cross-document target', async ({ onTestFinished }) => {
  const studio = new OfficeStudio(), units = pdfUnitsFor(studio), source = units.create(), target = units.create()
  onTestFinished(() => studio.dispose())
  const a = source.addLink('page-1', link.params.rectangle, { kind: 'page', pageId: 'page-1' })!
  const b = target.addLink('page-1', link.params.rectangle, { kind: 'page', pageId: 'page-1' })!
  source.startRecording()
  source.moveLink('page-1', a, .4, .5)
  source.stopRecording()
  const take = target.getRecordingSources()[0]!, pages = { 'page-1': 'page-1' }
  expect(take.objects[0]).toMatchObject({ layer: 'link', id: a })
  const key = take.objects[0]!.key
  await expect(target.replayRecordingFrom(take, { pages })).rejects.toThrow()
  await expect(target.replayRecordingFrom(take, { pages, objects: { [key]: 'missing' } })).rejects.toThrow()
  const mapping = { pages, objects: { [key]: b } }
  expect(await target.replayRecordingFrom(take, mapping)).toEqual({ result: true, index: -1 })
  expect(target.getLinks('page-1')[0]).toMatchObject({ id: b, rectangle: { x: .4, y: .5 } })
  expect(target.undo()).toBe(true)
  await expect(target.replayRecordingFrom(take, mapping)).rejects.toThrow()
})

test('cross-PDF replay maps insertions, links and page identities before publishing', async ({ onTestFinished }) => {
  const studio = new OfficeStudio(), units = pdfUnitsFor(studio), source = units.create(), target = units.create()
  onTestFinished(() => studio.dispose())
  const existing = target.insertPage(1)!
  source.startRecording()
  const added = source.insertPage(1)!
  const linkId = source.addLink('page-1', link.params.rectangle, { kind: 'page', pageId: added.getId() })!
  source.moveLink('page-1', linkId, .4, .5)
  source.stopRecording()
  const take = target.getRecordingSources()[0]!
  expect(take).toMatchObject({ pages: ['page-1'], stepCount: 3 })
  expect(take).not.toHaveProperty('steps')
  const before = target.getRevision()
  await expect(target.replayRecordingFrom(take, { pages: {} })).rejects.toThrow()
  const pages = { 'page-1': existing.getId() }
  await expect(target.replayRecordingFrom(take, { pages, order: [1, 0] })).rejects.toThrow()
  await expect(target.replayRecordingFrom({ ...take }, { pages })).rejects.toThrow()
  expect(target.getRevision()).toBe(before)
  expect(await target.replayRecordingFrom(take, { pages })).toEqual({ result: true, index: -1 })
  const copy = target.getPageByIndex(1)!
  expect(copy.getId()).not.toBe(added.getId())
  expect(existing.getLinks()[0]).toMatchObject({ target: { kind: 'page', pageId: copy.getId() }, rectangle: { x: .4, y: .5 } })
  expect(target.getLinks('page-1')).toEqual([])
  expect([target.undo(), target.undo(), target.undo()]).toEqual([true, true, true])
  expect(target.getPageCount()).toBe(2)
})

for (const reason of ['copy', 'field']) test(`cross-PDF ${reason} permission refresh interrupts replay between steps`, async ({ onTestFinished }) => {
  const studio = new OfficeStudio(), units = pdfUnitsFor(studio), source = units.create(), target = units.create()
  onTestFinished(() => studio.dispose())
  source.startRecording()
  source.changePages(rotate.params.change)
  source.changePages(rotate.params.change)
  source.stopRecording()
  const take = target.getRecordingSources()[0]!, pages = { 'page-1': 'page-1' }
  const observer = studio.events.addEvent('CommandExecuted', e => {
    if (e.id === rotate.id) queueMicrotask(() => {
      if (reason === 'field') source.refreshFormFieldPermissions()
      else units.providePermission(source.getId(), grant => grant.operation !== 'copy')
    })
  })
  expect(await target.replayRecordingFrom(take, { pages })).toMatchObject({ result: false, index: 1 })
  observer.dispose()
  expect(target.getPages()[0]!.rotation).toBe(90)
  expect(target.getRecordingSources()).toEqual([])
  await expect(target.replayRecordingFrom(take, { pages })).rejects.toThrow()
})

test('reordered recordings require live pages, links and reply parents before dispatch', () => {
  const pageId = 'page-1'
  const note = { id: PDF_COMMANDS.addAnnotation, resultId: 'note', params: { pageId,
    input: { kind: 'text', content: 'parent', bounds: [.1, .1, .2, .2] } } } as const
  const reply = { id: PDF_COMMANDS.updateAnnotation, params: { pageId, id: 'reply', patch: { parentId: 'note' } } } as const
  const remove = { id: PDF_COMMANDS.removeLink, params: { pageId, linkId: 'note' } } as const
  const move = { id: PDF_COMMANDS.updateLink, params: { pageId, linkId: 'note', position: { x: .1, y: .1 } } } as const
  const drop = { id: PDF_COMMANDS.changePages, params: { change: { type: 'delete-many', pageIds: [pageId] } } } as const
  const steps = [note, reply, move, remove, drop]
  expect(editPdfRecording(steps, [0, 2, 3, 1, 4])).toHaveLength(5)
  for (const order of [[1], [1, 0], [3, 2], [4, 0], [0, 4, 1]]) {
    expect(() => editPdfRecording(steps, order)).toThrow()
  }
})

test('cross-document replay rejects stale page mappings even without object mappings', async ({ onTestFinished }) => {
  const studio = new OfficeStudio(), units = pdfUnitsFor(studio), source = units.create(), target = units.create()
  onTestFinished(() => studio.dispose())
  source.startRecording()
  source.insertPage(1)
  source.stopRecording()
  const take = target.getRecordingSources()[0]!
  target.insertPage(1)
  await expect(target.replayRecordingFrom(take, { pages: { 'page-1': 'page-1' } })).rejects.toThrow()
  expect(target.getPageCount()).toBe(2)
})

test('queued PDF commands reject a changed sequence before the first step', async ({ onTestFinished }) => {
  const studio = new OfficeStudio(), target = pdfUnitsFor(studio).create()
  onTestFinished(() => studio.dispose())
  for (const id of [PDF_COMMANDS.runSequence, PDF_COMMANDS.runSequenceAsync]) {
    const request = { unitId: target.getId(), steps: [rotate] }
    const result = studio.executeCommand(id, request)
    request.steps.push(rotate)
    await expect(result).rejects.toThrow()
    expect(target.canUndo()).toBe(false)
  }
})
