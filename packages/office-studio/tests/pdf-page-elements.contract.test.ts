import { expect, test } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { PDF_COMMANDS, pdfUnitsFor } from '../src/api/pdf-facade.ts'
import { FPdfAnnotation } from '../src/api/pdf-annotation.ts'

function fixture(cleanup: (callback: () => void) => void) {
  const studio = new OfficeStudio(), units = pdfUnitsFor(studio), pdf = units.create({ width: 200, height: 400 })
  cleanup(() => studio.dispose())
  return { studio, units, pdf, page: pdf.getPageByIndex(0)! }
}

test('materialized page elements follow content order, then annotation order, keeping live handles across undo', context => {
  const { page, pdf } = fixture(context.onTestFinished)
  const text = page.insertTextBox({ id: 'box', text: 'before', width: 100, height: 50 })
  const divider = page.insertDivider({ id: 'line', index: 0, left: 0, top: 100, width: 100, height: 4 })
  const highlight = page.insertAnnotation({ id: 'mark', annotationType: 'highlight', left: 25, top: 50, width: 100, height: 50,
    markup: { color: '#ffcc00', opacity: .25, quadPoints: [] } })
  const underline = page.insertAnnotation({ id: 'first', index: 0, annotationType: 'underline' })
  const ids = () => page.getElements().map(item => item.getId())
  expect(ids()).toEqual([divider.getId(), text.getId(), 'first', 'mark'])
  expect(page.getElementById('first')).toBeInstanceOf(FPdfAnnotation)
  expect(page.getElementById('missing')).toBeNull()
  expect(highlight.getMarkup()).toMatchObject({ color: '#ffcc00', opacity: .25, quadPoints: [[[25, 50], [125, 50], [25, 100], [125, 100]]] })
  expect(highlight.getInk()).toBeNull()
  const snapshot = page.getData()
  expect(snapshot.index).toBe(0)
  expect(snapshot.contentObjects).not.toBe(page.getGeometry().contentObjects)
  const revision = pdf.getRevision()
  underline.setStyle({ fill: { color: '#123' }, stroke: { width: 2 }, opacity: .6 })
  expect(underline.getStyle()).toMatchObject({ fill: { color: '#112233' }, stroke: { width: 2 }, opacity: .6 })
  expect(pdf.getRevision()).toBe(revision + 1)
  expect(ids()).toEqual(['line', 'box', 'first', 'mark'])
  underline.remove()
  expect(() => underline.getStyle()).toThrow(/no longer/)
  expect(pdf.undo()).toBe(true)
  expect(underline.getStyle().opacity).toBe(.6)
  expect(pdf.undo()).toBe(true)
  expect(underline.getStyle().opacity).toBe(1)
  expect(pdf.redo()).toBe(true)
  expect(ids()).toEqual(['line', 'box', 'first', 'mark'])
  expect(() => page.insertAnnotation({ annotationType: 'highlight', id: 'box' })).toThrow(/duplicate/)
  expect(() => page.insertAnnotation({ annotationType: 'highlight', id: 'first' })).toThrow(/duplicate/)
  expect(() => page.insertAnnotation({ annotationType: 'highlight', index: 3 })).toThrow(/index/)
})

test('ink points scale with their frame on rotated pages and a locked or rewritten update cannot publish', context => {
  const { studio, pdf, page, units } = fixture(context.onTestFinished)
  page.rotate(90)
  const ink = page.insertAnnotation({ annotationType: 'ink', left: 50, top: 25, width: 100, height: 50,
    ink: { paths: [[[50, 25], [150, 75]]], stroke: { color: '#aabbcc', width: 4, opacity: .4 } } })
  expect(ink.getData().strokes).toEqual([[[.125, .125], [.375, .375]]])
  ink.setPosition(100, 50).setSize(200, 100)
  expect(ink.getInk()).toEqual({ paths: [[[100, 50], [300, 150]]], stroke: { color: '#aabbcc', width: 4, opacity: .4 } })
  expect(ink.getMarkup()).toBeNull()
  const before = pdf.getRevision(), lock = studio.acquireCommandLock([PDF_COMMANDS.updateAnnotation],
    { id: 'annotation-lock', message: 'locked' }, { unitId: pdf.getId() })
  try { expect(() => ink.setStyle({ opacity: .8 })).toThrow() } finally { lock.dispose() }
  const veto = studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === PDF_COMMANDS.updateAnnotation) (event.params as { patch: { opacity: number } }).patch.opacity = .2
  })
  try { expect(() => ink.setStyle({ opacity: .5 })).toThrow() } finally { veto.dispose() }
  const deny = units.providePermission(pdf.getId(), ({ action }) => action !== 'annotate')
  try { expect(() => ink.remove()).toThrow() } finally { deny.dispose() }
  expect(() => ink.setStyle({ opacity: Infinity })).toThrow(RangeError)
  expect(() => page.insertAnnotation({ annotationType: 'ink', ink: { paths: [] } })).toThrow(RangeError)
  expect(pdf.getRevision()).toBe(before)
  expect(ink.getStyle().opacity).toBe(.4)
})


test('shape handles share an atomic point transform, preserve flat lines and reject stale updates', context => {
  const { page, pdf, studio } = fixture(context.onTestFinished)
  page.rotate(90)
  page.addContentObject({ kind: 'rectangle', bounds: [0, 0, .25, .5] }, { id: 'rect' })
  page.addContentObject({ kind: 'line', bounds: [0, .25, 1, .25] }, { id: 'line' })
  page.addContentObject({ kind: 'ellipse', bounds: [.75, .25, 1, .5] }, { id: 'oval' })
  expect(page.getShapes().map(item => item.getType())).toEqual(['rectangle', 'line', 'ellipse'])
  const rect = page.getElementById('rect')!, line = page.getElementById('line')!
  const before = rect.getTransform(), revision = pdf.getRevision()
  const next = { left: 50, top: 25, width: 200, height: 100, rotation: 35, flipX: true, flipY: true }
  rect.setTransform(next).setTransform(next)
  expect(rect.getTransform()).toEqual(next)
  expect(pdf.getRevision()).toBe(revision + 1)
  expect(pdf.undo()).toBe(true)
  expect(rect.getTransform()).toEqual(before)
  expect(pdf.redo()).toBe(true)
  expect(rect.getTransform()).toEqual(next)
  line.setPosition(0, 100).setRotation(30)
  expect(line.getTransform()).toMatchObject({ width: 400, height: 0, top: 100, rotation: 30 })
  const lock = studio.acquireCommandLock([PDF_COMMANDS.updateContentObject], { id: 'no-transform', message: 'locked' }, { unitId: pdf.getId() })
  try { expect(() => rect.setTransform(before)).toThrow() } finally { lock.dispose() }
  const veto = studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === PDF_COMMANDS.updateContentObject) (event.params as { id: string }).id = 'oval'
  })
  try { expect(() => rect.setTransform(before)).toThrow() } finally { veto.dispose() }
  expect(() => rect.setSize(0, 1)).toThrow(RangeError)
  expect(rect.getTransform()).toEqual(next)
  rect.remove()
  expect(() => rect.setTransform(before)).toThrow(/no longer/)
  expect(pdf.undo()).toBe(true)
  expect(rect.getTransform()).toEqual(next)
})

test('annotations reserve their IDs against content insertion and reject unsupported transforms without partial edits', context => {
  const { page, pdf } = fixture(context.onTestFinished)
  const mark = page.insertAnnotation({ id: 'reserved', annotationType: 'highlight' })
  const placement = { left: 50, top: 100, width: 100, height: 100, rotation: 0, flipX: false, flipY: false }
  mark.setTransform(placement)
  const revision = pdf.getRevision()
  expect(() => page.insertTextBox({ id: 'reserved', text: 'ambiguous' })).toThrow(/duplicate/)
  expect(() => mark.setTransform({ ...placement, left: 0, flipX: true })).toThrow(RangeError)
  expect(() => mark.setRotation(15)).toThrow(RangeError)
  expect(mark.getTransform()).toEqual(placement)
  expect(pdf.getRevision()).toBe(revision)
})
