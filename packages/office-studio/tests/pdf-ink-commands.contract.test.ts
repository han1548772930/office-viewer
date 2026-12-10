import { expect, test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { PDF_COMMANDS, pdfUnitsFor } from '../src/api/pdf-facade.ts'

// Drafts for the final unified validation stage; no WASM or rendering is required.
const ink = { kind: 'ink' as const, bounds: [.1, .1, .8, .8] as const, strokes: [[[.1, .1], [.8, .8]]] as const }

test('page ink clearing is atomic, includes its reply thread and preserves a neighboring page through undo/redo', context => {
  const studio = new OfficeStudio({ currentUserId: 'author' })
  context.onTestFinished(() => studio.dispose())
  const pdf = pdfUnitsFor(studio).create(), first = pdf.getPages()[0]!.id
  pdf.insertPage(1)
  const other = pdf.getPages()[1]!.id
  const one = pdf.addAnnotation(first, ink)!, two = pdf.addAnnotation(first, ink)!
  const reply = pdf.addAnnotation(first, { kind: 'text', bounds: [.2, .2, .3, .3], content: 'ink reply', parentId: one })!
  const kept = pdf.addAnnotation(first, { kind: 'text', bounds: [.4, .4, .5, .5], content: 'kept note' })!
  const otherInk = pdf.addAnnotation(other, ink)!
  const before = pdf.getPages(), revision = pdf.getRevision()
  expect(pdf.canClearInk(first)).toBe(true)
  expect(pdf.getPageById(first)!.clearInk()).toBe(true)
  expect(pdf.getRevision()).toBe(revision + 1)
  expect(pdf.getAnnotations(first).map(annotation => annotation.id)).toEqual([kept])
  expect(pdf.getAnnotations(other).map(annotation => annotation.id)).toEqual([otherInk])
  expect(pdf.clearInk(first)).toBe(false)
  expect(pdf.getRevision()).toBe(revision + 1)
  expect(pdf.undo()).toBe(true)
  expect(pdf.getPages()).toEqual(before)
  expect(pdf.getAnnotations(first).map(annotation => annotation.id)).toEqual([one, two, reply, kept])
  expect(pdf.redo()).toBe(true)
  expect(pdf.getAnnotations(first).map(annotation => annotation.id)).toEqual([kept])
})

test('a clear-ink lock or cancellable event preserves the model and history', context => {
  const studio = new OfficeStudio()
  context.onTestFinished(() => studio.dispose())
  const pdf = pdfUnitsFor(studio).create(), pageId = pdf.getPages()[0]!.id
  pdf.addAnnotation(pageId, ink)
  const before = pdf.getPages(), revision = pdf.getRevision()
  const lock = studio.acquireCommandLock([PDF_COMMANDS.clearInk], { id: 'retain-ink', message: 'Retain authored ink' }, { unitId: pdf.getId() })
  expect(pdf.canClearInk(pageId)).toBe(false)
  expect(() => pdf.clearInk(pageId)).toThrow()
  lock.dispose()
  const veto = studio.events.addEvent('BeforeCommandExecute', event => { if (event.id === PDF_COMMANDS.clearInk) event.cancel = true })
  expect(pdf.clearInk(pageId)).toBe(false)
  expect(pdf.getPages()).toBe(before)
  expect(pdf.getRevision()).toBe(revision)
  veto.dispose()
  expect(pdf.clearInk(pageId)).toBe(true)
  expect(pdf.undo()).toBe(true)
  expect(pdf.getPages()).toEqual(before)
})

test('a native clear request cannot be retargeted to another page by a command callback', context => {
  const studio = new OfficeStudio()
  context.onTestFinished(() => studio.dispose())
  const pdf = pdfUnitsFor(studio).create(), pageId = pdf.getPages()[0]!.id
  pdf.insertPage(1)
  const other = pdf.getPages()[1]!.id
  pdf.addAnnotation(pageId, ink); pdf.addAnnotation(other, ink)
  const before = pdf.getPages(), revision = pdf.getRevision()
  const rewrite = studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === PDF_COMMANDS.clearInk) (event.params as { pageId: string }).pageId = other
  })
  expect(() => pdf.clearInk(pageId)).toThrow(/changed/)
  expect(pdf.getPages()).toBe(before)
  expect(pdf.getRevision()).toBe(revision)
  rewrite.dispose()
})
