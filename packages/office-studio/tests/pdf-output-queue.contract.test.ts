import { expect, test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { PDF_COMMANDS, pdfUnitsFor } from '../src/api/pdf-facade.ts'
import { capturePdfOutputRequest, snapshotPdfOutputOptions } from '../src/api/pdf-output-request.ts'

const settings = () => ({ pageIds: ['page-1'], archiveTags: { language: 'zh-CN', pages: [{ pageId: 'page-1', altText: '封面' }] } })

test.each([
  [PDF_COMMANDS.changePageFrame, { change: { type: 'crop', pageId: 'page-1', bounds: [0, 0, .8, .8] } }],
  [PDF_COMMANDS.editOutline, { changes: [{ type: 'remove', id: 'outline' }] }],
  [PDF_COMMANDS.updateMetadata, { patch: { title: 'Title' } }],
  [PDF_COMMANDS.applyRedactions, { selections: [{ pageId: 'page-1', regions: [{ bounds: [0, 0, .1, .1] }] }] }],
  [PDF_COMMANDS.designFormFields, { change: { fields: [] } }],
  [PDF_COMMANDS.replaceText, { query: 'before', replacement: 'after' }],
] as const)('queued %s pins the native edit and callback before dispatch', async (id, edit) => {
  const studio = new OfficeStudio()
  try {
    const pdf = pdfUnitsFor(studio).create()
    const request = { ...edit, unitId: pdf.getId(), options: { onMetrics: () => {} } }
    const first = studio.executeCommand(id, request)
    request.options.onMetrics = () => {}
    await expect(first).rejects.toMatchObject({ name: 'AbortError' })
    const second = studio.executeCommand(id, request)
    Reflect.set(request, Object.keys(edit)[0]!, null)
    await expect(second).rejects.toMatchObject({ name: 'AbortError' })
    expect(pdf.canUndo()).toBe(false)
  } finally { studio.dispose() }
})

test('output snapshots retain the original page descriptions and callbacks without revealing credentials', async t => {
  const studio = new OfficeStudio(), pdf = pdfUnitsFor(studio).create()
  t.onTestFinished(() => studio.dispose())
  const options = settings(), signal = new AbortController().signal, onMetrics = () => {}
  const seen: unknown[] = []
  studio.events.addEvent('BeforeCommandExecute', event => { seen.push(event.params); event.cancel = true })
  const job = pdf.downloadAs('pdfa', { ...options, signal, onMetrics })
  options.pageIds.length = 0
  options.archiveTags.pages[0]!.altText = 'changed'
  await expect(job).rejects.toMatchObject({ name: 'AbortError' })
  await expect(pdf.protectPdf({ openingPassword: 'access', ownerPassword: 'owner', print: false })).rejects.toMatchObject({ name: 'AbortError' })
  await expect(pdf.exportPdf({ password: 'hidden' })).rejects.toMatchObject({ name: 'AbortError' })
  expect(seen).toEqual([{ unitId: pdf.getId(), format: 'pdfa', options: { ...settings(), signal, onMetrics } },
    { unitId: pdf.getId(), options: { print: false } }, { unitId: pdf.getId(), options: {} }])
})

test('direct PDF commands pin the format before the microtask and reject mutation by listeners', async t => {
  const studio = new OfficeStudio(), pdf = pdfUnitsFor(studio).create()
  t.onTestFinished(() => studio.dispose())
  const params = { unitId: pdf.getId(), format: 'png', options: { pageIds: ['page-1'] } }
  let seen = 0
  studio.events.addEvent('BeforeCommandExecute', event => {
    seen++
    const request = event.params as { options: ReturnType<typeof settings> }
    request.options.archiveTags.pages[0]!.altText = 'changed'
  })
  const job = studio.executeCommand(PDF_COMMANDS.downloadAs, params)
  params.format = 'docx'
  await expect(job).rejects.toMatchObject({ name: 'AbortError' })
  expect(seen).toBe(0)
  await expect(pdf.downloadAs('pdfa', settings())).rejects.toMatchObject({ name: 'AbortError' })
  expect(seen).toBe(1)
})

test('selected pages, print callbacks, abort signals and explicit undefined participate in the guard', () => {
  const params = { options: { pageIds: ['page-1'], onPrepared: () => {}, signal: new AbortController().signal } }
  for (const patch of [{ onPrepared: () => {} }, { signal: new AbortController().signal }, { pageIds: [] }, { scope: undefined }]) {
    const input = { options: snapshotPdfOutputOptions(params.options) }, guard = capturePdfOutputRequest(input)
    guard.assertCurrent()
    Object.assign(input.options, patch)
    expect(() => guard.assertCurrent()).toThrow(/request changed/)
  }
  let reads = 0
  expect(() => snapshotPdfOutputOptions({ get pageIds() { reads++; return [] } })).toThrow()
  expect(reads).toBe(0)
  expect(() => snapshotPdfOutputOptions({ pageIds: new Array(5) })).toThrow()
})

test('output rechecks copy permission and per-unit locks before Worker dispatch', async t => {
  const studio = new OfficeStudio(), units = pdfUnitsFor(studio), pdf = units.create()
  t.onTestFinished(() => studio.dispose())
  const deny = units.providePermission(pdf.getId(), context => context.operation !== 'copy')
  await expect(studio.executeCommand(PDF_COMMANDS.downloadAs, { unitId: pdf.getId(), format: 'txt' })).rejects.toThrow()
  deny.dispose()
  studio.events.addEvent('BeforeCommandExecute', () => {
    studio.acquireCommandLock([PDF_COMMANDS.export], { id: 'test', message: 'locked' }, { unitId: pdf.getId() })
  })
  await expect(pdf.exportPdf()).rejects.toThrow()
})

test('split preflights every group and snapshots page order before the first pull', async t => {
  const studio = new OfficeStudio(), pdf = pdfUnitsFor(studio).create()
  t.onTestFinished(() => studio.dispose())
  const first = pdf.getPages()[0]!.id, second = pdf.insertPage()!.getId()
  const seen: unknown[] = []
  studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === PDF_COMMANDS.export) { seen.push(event.params); event.cancel = true }
  })
  expect(() => pdf.splitPdf([[first], ['missing']])).toThrow()
  expect(() => pdf.splitPdf([[first], [first]])).toThrow()
  expect(() => pdf.splitPdf([[first], []])).toThrow()
  const groups = [[second], [first]], files = pdf.splitPdf(groups, { fileName: 'Parts.PDF' })
  groups.reverse()
  expect(seen).toHaveLength(0)
  await expect(files.next()).rejects.toMatchObject({ name: 'AbortError' })
  expect(seen).toEqual([{ unitId: pdf.getId(), options: { pageIds: [second], fileName: 'Parts-1.pdf' } }])
  const pending = pdf.splitPdf(groups)
  pdf.insertPage()
  await expect(pending.next()).rejects.toMatchObject({ name: 'AbortError' })
  expect(seen).toHaveLength(1)
})
