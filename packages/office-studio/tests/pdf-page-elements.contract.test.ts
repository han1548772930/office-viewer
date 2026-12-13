import { pdfObjectMenuItems } from '../src/components/pdf/pdf-object-menu.ts'
import { pdfAnnotationAboveContent } from '../src/features/pdf/pdf-element-stack.ts'
import { hitPdfAnnotation } from '../src/components/pdf/pdf-annotation-tools.ts'
import { hitContentObject } from '../src/components/pdf/pdf-content-interaction.ts'
import { pdfObjectReplacementTargets, applyPdfObjectReplacements } from '../src/features/pdf/pdf-content-replacement.ts'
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
  expect(ink.getInk()).toEqual({ paths: [[[100, 50], [300, 150]]], stroke: { color: '#aabbcc', width: 4, opacity: .4,
    dash: [], dashPhase: 0, lineCap: 'round', lineJoin: 'round', miterLimit: 10 } })
  expect(ink.getMarkup()).toBeNull()
  const before = pdf.getRevision(), lock = studio.acquireCommandLock([PDF_COMMANDS.updateAnnotation],
    { id: 'annotation-lock', message: 'locked' }, { unitId: pdf.getId() })
  try { expect(() => ink.setStyle({ opacity: .8 })).toThrow() } finally { lock.dispose() }
  const veto = studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === PDF_COMMANDS.updateAnnotation) (event.params as { patch: { opacity: number } }).patch.opacity = .2
  })
  try { expect(() => ink.setStyle({ opacity: .5 })).toThrow() } finally { veto.dispose() }
  const deny = units.providePermission(pdf.getId(), ({ operation }) => operation !== 'annotate')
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

test('annotations reserve their IDs against content insertion and reject invalid transforms without partial edits', context => {
  const { page, pdf } = fixture(context.onTestFinished)
  const mark = page.insertAnnotation({ id: 'reserved', annotationType: 'highlight' })
  const placement = { left: 50, top: 100, width: 100, height: 100, rotation: 0, flipX: false, flipY: false }
  mark.setTransform(placement)
  const revision = pdf.getRevision()
  expect(() => page.insertTextBox({ id: 'reserved', text: 'ambiguous' })).toThrow(/duplicate/)
  expect(() => mark.setTransform({ ...placement, left: -1, flipX: true })).toThrow(RangeError)
  expect(() => mark.setRotation(Infinity)).toThrow(RangeError)
  expect(mark.getTransform()).toEqual(placement)
  expect(pdf.getRevision()).toBe(revision)
})


test('locked and hidden objects retain their layer, are skipped by selection and cannot leak through replace', context => {
  const { pdf, page, studio, units } = fixture(context.onTestFinished)
  const first = page.insertTextBox({ id: 'under', text: 'first', left: 0, top: 0, width: 100, height: 100 })
  const top = page.insertTextBox({ id: 'over', text: 'second', left: 0, top: 0, width: 100, height: 100 })
  const hit = () => hitContentObject(page.getContentObjects(), { x: .2, y: .1 }, 200, 400, 0)?.id
  expect(hit()).toBe('over')
  const before = pdf.getRevision()
  top.setLocked(false).setVisible(true).setLocked(true).setLocked(true)
  expect(pdf.getRevision()).toBe(before + 1)
  expect(hit()).toBe('under')
  expect(page.updateContentObject('over', { locked: false, text: 'bypass' })).toBe(false)
  expect(page.moveContentObject('over', 0)).toBe(false)
  expect(page.removeContentObject('over')).toBe(false)
  expect(() => top.setRotation(90)).toThrow()
  expect(pdfObjectReplacementTargets(page.getContentObjects())).toEqual([{ id: '1', text: 'first' }])
  expect(applyPdfObjectReplacements(page.getContentObjects(), new Map([['1', 'new'], ['2', 'ignored']])).map(item => item.text)).toEqual(['new', 'second'])
  top.setVisible(false).setLocked(false)
  expect(page.getElementById('over')?.getId()).toBe('over')
  expect(page.getElements().map(item => item.getId())).toEqual(['under', 'over'])
  expect(hit()).toBe('under')
  expect(pdf.undo()).toBe(true)
  expect(top.isLocked()).toBe(true)
  expect(top.isVisible()).toBe(false)
  expect(pdf.redo()).toBe(true)
  const lock = studio.acquireCommandLock([PDF_COMMANDS.updateContentObject], { id: 'state', message: 'blocked' }, { unitId: pdf.getId() })
  try { expect(() => top.setVisible(true)).toThrow() } finally { lock.dispose() }
  const deny = units.providePermission(pdf.getId(), ({ action }) => action !== 'edit')
  try { expect(() => first.setLocked(true)).toThrow() } finally { deny.dispose() }
  top.setVisible(true)
  expect(hit()).toBe('over')
  expect(() => top.setVisible(null as unknown as boolean)).toThrow(TypeError)
})

test('annotation flags are independent, reversible and cannot bypass command or thread locks', context => {
  const { page, pdf, units, studio } = fixture(context.onTestFinished)
  const bounds = [.2, .2, .3, .3] as const
  const root = page.addAnnotation({ kind: 'text', bounds, content: 'parent' })!
  const id = page.addAnnotation({ kind: 'text', bounds, content: 'protected reply', parentId: root })!
  const reply = page.getAnnotationElements().find(item => item.getId() === id)!
  reply.setLocked(true).setVisible(false)
  const revision = pdf.getRevision()
  expect(reply.isVisible()).toBe(false)
  expect(reply.isLocked()).toBe(true)
  expect(page.getAnnotations().map(item => item.id)).toEqual([root, id])
  expect(page.removeAnnotation(root)).toBe(false)
  expect(page.updateAnnotation(id, { locked: false, content: 'changed' })).toBe(false)
  expect(() => reply.remove()).toThrow()
  expect(() => reply.setStyle({ opacity: .5 })).toThrow()
  expect(() => page.addAnnotation({ kind: 'text', bounds, parentId: id })).toThrow()
  const deny = units.providePermission(pdf.getId(), ({ operation }) => operation !== 'annotate')
  try { expect(() => reply.setLocked(false)).toThrow() } finally { deny.dispose() }
  const lock = studio.acquireCommandLock([PDF_COMMANDS.updateAnnotation], { id: 'flags', message: 'locked' }, { unitId: pdf.getId() })
  try { expect(() => reply.setVisible(true)).toThrow() } finally { lock.dispose() }
  reply.setLocked(true).setVisible(false)
  expect(pdf.getRevision()).toBe(revision)
  expect(pdf.undo()).toBe(true)
  expect(reply.isVisible()).toBe(true)
  expect(reply.isLocked()).toBe(true)
  expect(pdf.redo()).toBe(true)
  expect(reply.isVisible()).toBe(false)
  reply.setLocked(false).setVisible(true)
  expect(reply.getData().content).toBe('protected reply')
  expect(page.removeAnnotation(root)).toBe(true)
  expect(page.getAnnotations()).toEqual([])
})

test('clear ink retains hidden and locked strokes, including across undo', context => {
  const { page, pdf } = fixture(context.onTestFinished)
  const ink = () => page.insertAnnotation({ annotationType: 'ink', left: 0, top: 0, width: 50, height: 50,
    ink: { paths: [[[1, 1], [49, 49]]] } })
  const hidden = ink().setVisible(false), locked = ink().setLocked(true), free = ink()
  expect(page.clearInk()).toBe(true)
  expect(page.canClearInk()).toBe(false)
  expect(page.getAnnotations().map(item => item.id)).toEqual([hidden.getId(), locked.getId()])
  expect(pdf.undo()).toBe(true)
  expect(free.getInk()?.paths).toHaveLength(1)
  expect(hidden.isVisible()).toBe(false)
  expect(locked.isLocked()).toBe(true)
})

test('annotation layer operations keep identities, ignore review records and share permission and history', context => {
  const { page, pdf, studio } = fixture(context.onTestFinished)
  const first = page.insertAnnotation({ id: 'first', annotationType: 'highlight' })
  const second = page.insertAnnotation({ id: 'second', annotationType: 'underline' })
  const last = page.insertAnnotation({ id: 'last', annotationType: 'strikeout' })
  const review = page.addAnnotation({ kind: 'text', bounds: [.1, .1, .2, .2], parentId: 'first', reviewState: 'completed' })
  expect(review).toBeTruthy()
  const ids = () => page.getAnnotations().map(item => item.id)
  expect(ids()).not.toContain(review)
  expect(page.getAnnotations().find(item => item.id === 'first')?.resolved).toBe(true)
  first.bringToFront()
  expect(ids()).toEqual(['second', 'last', 'first'])
  const revision = pdf.getRevision()
  first.bringForward()
  expect(pdf.getRevision()).toBe(revision)
  expect(pdf.undo()).toBe(true)
  expect(ids()).toEqual(['first', 'second', 'last'])
  expect(pdf.redo()).toBe(true)
  last.sendBackward()
  second.bringForward()
  first.sendToBack()
  expect(ids()).toEqual(['first', 'last', 'second'])
  const lock = studio.acquireCommandLock([PDF_COMMANDS.moveAnnotation], { id: 'order', message: 'locked' }, { unitId: pdf.getId() })
  try { expect(() => last.bringToFront()).toThrow() } finally { lock.dispose() }
  second.setLocked(true)
  expect(() => second.sendToBack()).toThrow()
  last.remove()
  expect(ids()).toEqual(['first', 'second'])
  expect(pdf.save().pages[0]?.annotationOrder).toEqual(ids())
  expect(page.moveAnnotation('first', 3)).toBe(false)
})


test('annotation transforms use physical points, preserve the author frame and hit the rotated polygon only', context => {
  const { pdf, page } = fixture(context.onTestFinished)
  const mark = page.insertAnnotation({ id: 'rotate', annotationType: 'highlight', left: 50, top: 100, width: 100, height: 50, rotation: 45 })
  const hit = (x: number, y: number) => hitPdfAnnotation(page.getAnnotations(), [x / 200, y / 400], page.getGeometry(), 200, 400)?.id
  expect(hit(100, 125)).toBe('rotate')
  expect(hit(50, 75)).toBeUndefined()
  const placement = mark.getTransform(), revision = pdf.getRevision()
  expect(placement).toMatchObject({ left: 50, top: 100, width: 100, height: 50, rotation: 45 })
  mark.setTransform({ ...placement, rotation: 90, flipX: true }).setRotation(90)
  expect(pdf.getRevision()).toBe(revision + 1)
  const point = mark.getMarkup()!.quadPoints![0]![0]
  expect(point[0]).toBeCloseTo(125)
  expect(point[1]).toBeCloseTo(175)
  expect(pdf.undo()).toBe(true)
  expect(mark.getTransform()).toEqual(placement)
  expect(pdf.redo()).toBe(true)
  page.rotate(90)
  expect(mark.getTransform()).toMatchObject({ width: 50, height: 100, rotation: 90, flipX: false, flipY: true })
  mark.setLocked(true)
  expect(() => mark.setRotation(0)).toThrow()
  expect(mark.getTransform().rotation).toBe(90)
})

test('ink reflection is reversible and an out-of-page rotation is atomic', context => {
  const { pdf, page } = fixture(context.onTestFinished)
  const ink = page.insertAnnotation({ annotationType: 'ink', width: 100, height: 50, ink: { paths: [[[25, 0], [75, 50]]] } })
  const initial = ink.getTransform(), revision = pdf.getRevision()
  expect(() => ink.setRotation(90)).toThrow(RangeError)
  expect(pdf.getRevision()).toBe(revision)
  ink.setTransform({ ...initial, flipY: true })
  expect(ink.getInk()!.paths).toEqual([[[25, 50], [75, 0]]])
  ink.setTransform(initial)
  expect(ink.getInk()!.paths).toEqual([[[25, 0], [75, 50]]])
  expect(() => ink.setTransform({ ...initial, flipX: 'yes' as unknown as boolean })).toThrow(RangeError)
})


test('annotation paint is independent of fill, copied, validated, removable and undoable', context => {
  const { page, pdf } = fixture(context.onTestFinished)
  const dash = [4, 2]
  const mark = page.insertAnnotation({ annotationType: 'highlight', markup: { color: '#ff0', opacity: .4,
    stroke: { color: '#f00', width: 2, opacity: .8, dash, dashPhase: .5, lineCap: 'square', lineJoin: 'bevel' } } })
  dash[1] = 5
  expect(mark.getStyle()).toMatchObject({ fill: { color: '#ffff00' }, opacity: .4, stroke: {
    color: '#ff0000', opacity: .8, width: 2, dash: [4, 2], dashPhase: .5, lineCap: 'square', lineJoin: 'bevel' } })
  const revision = pdf.getRevision()
  expect(() => mark.setStyle({ fill: { color: '#111' }, stroke: { dash: [0, 0] } })).toThrow()
  expect(() => mark.setStyle({ stroke: { opacity: 1.2 } })).toThrow()
  expect(pdf.getRevision()).toBe(revision)
  mark.setStyle({ stroke: null })
  expect(mark.getData().paint).toBeUndefined()
  expect(mark.getMarkup()!.color).toBe('#ffff00')
  expect(pdf.undo()).toBe(true)
  expect(mark.getMarkup()!.stroke?.color).toBe('#ff0000')
  mark.setStyle({ opacity: .6 })
  expect(mark.getStyle().stroke?.opacity).toBe(.8)
})


test('rotated stamps hit the artwork frame, preserve dimensions on moves and reset without drift', context => {
  const { pdf, page } = fixture(context.onTestFinished)
  page.addAnnotation({ kind: 'stamp', stampName: 'SB_Draft', bounds: [.25, .25, .75, .375] }, { id: 'stamp' })
  const stamp = new FPdfAnnotation(page, 'stamp'), initial = stamp.getTransform()
  const revision = pdf.getRevision()
  stamp.setTransform({ ...initial, rotation: 45, flipX: true })
  const hit = (x: number, y: number) => hitPdfAnnotation(page.getAnnotations(), [x / 200, y / 400], page.getGeometry(), 200, 400)?.id
  expect(hit(100, 125)).toBe('stamp')
  expect(hit(50, 75)).toBeUndefined()
  expect(pdf.getRevision()).toBe(revision + 1)
  stamp.setPosition(60, 120)
  expect(stamp.getTransform()).toMatchObject({ left: 60, top: 120, width: 100, height: 50, rotation: 45, flipX: true })
  expect(pdf.undo()).toBe(true)
  expect(stamp.getTransform()).toEqual({ ...initial, rotation: 45, flipX: true })
  expect(() => stamp.setPosition(0, 0)).toThrow(RangeError)
  expect(pdf.redo()).toBe(true)
  stamp.setTransform(initial)
  expect(stamp.getData().bounds).toEqual([.25, .25, .75, .375])
  expect(stamp.getTransform()).toEqual(initial)
})


test('a note icon owns its placement, replies retain their original thread and cannot rotate separately', context => {
  const { pdf, page } = fixture(context.onTestFinished)
  page.addAnnotation({ kind: 'text', bounds: [.25, .25, .75, .375], content: 'comment' }, { id: 'note' })
  page.addAnnotation({ kind: 'text', bounds: [.25, .25, .75, .375], content: 'response', parentId: 'note' }, { id: 'response' })
  const note = new FPdfAnnotation(page, 'note'), reply = new FPdfAnnotation(page, 'response')
  const initial = note.getTransform(), revision = pdf.getRevision()
  note.setTransform({ ...initial, rotation: 45, flipY: true })
  const hit = (x: number, y: number) => hitPdfAnnotation(page.getAnnotations(), [x / 200, y / 400], page.getGeometry(), 200, 400)?.id
  expect(hit(100, 125)).toBe('note')
  expect(hit(50, 75)).toBeUndefined()
  expect(() => reply.setRotation(90)).toThrow()
  expect(pdf.getRevision()).toBe(revision + 1)
  expect(pdf.undo()).toBe(true)
  expect(note.getTransform()).toEqual(initial)
  expect(pdf.redo()).toBe(true)
  expect(note.getTransform()).toMatchObject({ rotation: 45, flipY: true })
  expect(page.getAnnotations().find(item => item.id === 'response')).toMatchObject({ parentId: 'note', content: 'response' })
})


test('page stack crosses content and annotations atomically, preserves peers and honors both permissions', context => {
  const { page, pdf, studio, units } = fixture(context.onTestFinished)
  const first = page.insertTextBox({ id: 'body', text: 'a', width: 80, height: 24 })
  const line = page.insertDivider({ id: 'line', width: 100, height: 4 })
  const mark = page.insertAnnotation({ id: 'mark', annotationType: 'highlight' })
  const second = page.insertAnnotation({ id: 'last', annotationType: 'underline' })
  const ids = () => page.getElements().map(item => item.getId())
  const initial = pdf.getRevision()
  mark.sendBackward()
  expect(ids()).toEqual(['body', 'mark', 'line', 'last'])
  expect(pdf.save().pages[0]!.elementStack).toBe('CACA')
  first.bringToFront()
  expect(ids()).toEqual(['mark', 'line', 'last', 'body'])
  expect(pdf.getRevision()).toBe(initial + 2)
  expect(pdf.undo()).toBe(true)
  expect(ids()).toEqual(['body', 'mark', 'line', 'last'])
  expect(pdf.redo()).toBe(true)
  const deny = units.providePermission(pdf.getId(), ({ operation }) => operation !== 'annotate')
  try {
    expect(() => first.sendToBack()).toThrow()
    expect(() => pdf.undo()).toThrow()
  } finally { deny.dispose() }
  const lock = studio.acquireCommandLock([PDF_COMMANDS.moveElement], { id: 'cross', message: 'locked' }, { unitId: pdf.getId() })
  try { expect(() => mark.bringToFront()).toThrow() } finally { lock.dispose() }
  expect(ids()).toEqual(['mark', 'line', 'last', 'body'])
  second.remove()
  expect(ids()).toEqual(['mark', 'line', 'body'])
  line.sendToBack()
  expect(ids()).toEqual(['line', 'mark', 'body'])
  mark.bringToFront()
  expect(page.getData().elementStack).toBeUndefined()
  expect(ids()).toEqual(['line', 'body', 'mark'])
})


test('restoring a PDF stack rejects missing slots and keeps the order after undoing a removal', async context => {
  const { page, pdf, units } = fixture(context.onTestFinished)
  page.insertTextBox({ id: 'box', text: 'A', width: 100, height: 35 })
  page.insertAnnotation({ id: 'mark', annotationType: 'highlight' }).sendToBack()
  const snapshot = pdf.save()
  const restored = await units.restore(snapshot, { id: 'stack-restored', makeCurrent: false })
  const copy = restored.getPageByIndex(0)!
  expect(copy.getElementOrder()).toEqual([{ layer: 'annotation', id: 'mark' }, { layer: 'content', id: 'box' }])
  copy.getElements()[0]!.remove()
  expect(copy.getData().elementStack).toBeUndefined()
  expect(restored.undo()).toBe(true)
  expect(copy.getElementOrder()).toEqual(page.getElementOrder())
  for (const elementStack of ['ACC', 'AAC', 'CA', 'AC?']) {
    const pages = [{ ...snapshot.pages[0]!, elementStack }]
    await expect(units.restore({ ...snapshot, pages }, { id: 'invalid-stack' })).rejects.toThrow()
    expect(units.hasId('invalid-stack')).toBe(false)
  }
})

test('a change of write guards during undo cannot consume the PDF stack history entry', context => {
  const { page, pdf, units } = fixture(context.onTestFinished)
  page.insertTextBox({ id: 'body', text: 'A', width: 90, height: 30 })
  page.insertAnnotation({ id: 'mark', annotationType: 'highlight' }).sendToBack()
  const handle = units.captureSynchronizedUnit(pdf.getId())
  const revision = pdf.getRevision()
  const guard = handle.guardWrite(() => guard.dispose())
  expect(() => pdf.undo()).toThrow()
  expect(pdf.getRevision()).toBe(revision)
  expect(page.getData().elementStack).toBe('AC')
  expect(pdf.undo()).toBe(true)
  expect(page.getData().elementStack).toBeUndefined()
  expect(pdf.redo()).toBe(true)
  expect(page.getData().elementStack).toBe('AC')
})


test('stack hit order counts hidden peers and distinguishes equal IDs in different layers', () => {
  const objects = [{ id: 'first' }, { id: 'same' }], notes = [{ id: 'same' }, { id: 'last' }]
  expect(pdfAnnotationAboveContent('CACA', objects, notes, objects[0]!, notes[0]!)).toBe(true)
  expect(pdfAnnotationAboveContent('CACA', objects, notes, objects[1]!, notes[0]!)).toBe(false)
  expect(pdfAnnotationAboveContent('CACA', objects, notes, objects[1]!, notes[1]!)).toBe(true)
  expect(pdfAnnotationAboveContent('AACC', objects, notes, objects[0]!, notes[1]!)).toBe(false)
})

for (const layer of ['content', 'annotation'] as const) {
  test(`removing ${layer} and restoring its interleaved slot only needs that layer's permission`, context => {
    const { page, units, pdf } = fixture(context.onTestFinished)
    const body = page.insertTextBox({ id: 'body', text: 'A', width: 90, height: 30 })
    const note = page.insertAnnotation({ id: 'memo', annotationType: 'highlight' })
    note.sendToBack()
    const original = page.getElementOrder()
    const deny = units.providePermission(pdf.getId(), ({ operation }) => operation !== (layer === 'content' ? 'annotate' : 'edit'))
    const target = layer === 'content' ? body : note
    target.remove()
    expect(page.getData().elementStack).toBeUndefined()
    expect(pdf.undo()).toBe(true)
    expect(page.getElementOrder()).toEqual(original)
    expect(pdf.canUndo()).toBe(false)
    expect(() => pdf.undo()).toThrow()
    expect(page.getElementOrder()).toEqual(original)
    expect(pdf.redo()).toBe(true)
    expect(page.getElementOrder()).toEqual(original.filter(item => item.layer !== layer))
    deny.dispose()
  })
}


test('note mention offsets follow UTF-16 edits, retain identity in history and reject invalid ranges', context => {
  const { pdf, page } = fixture(context.onTestFinished)
  const mentions = [{ start: 3, label: '@张', userId: 'u42' }]
  page.addAnnotation({ kind: 'text', content: '😀 @张 审核', mentions, bounds: [.1, .2, .3, .4] }, { id: 'tagged' })
  const note = new FPdfAnnotation(page, 'tagged')
  expect(note.getData().mentions).toEqual(mentions)
  expect(page.updateAnnotation('tagged', { content: '请 😀 @张 审核' })).toBe(true)
  expect(note.getData().mentions).toEqual([{ ...mentions[0], start: 5 }])
  const revision = pdf.getRevision()
  expect(() => page.updateAnnotation('tagged', { mentions })).toThrow()
  expect(() => page.updateAnnotation('tagged', { mentions: [5, 5].map(start => ({ start, label: '@张' })) })).toThrow()
  expect(pdf.getRevision()).toBe(revision)
  expect(page.updateAnnotation('tagged', { content: '请 😀 @林 审核' })).toBe(true)
  expect(note.getData().mentions).toBeUndefined()
  expect(pdf.undo()).toBe(true)
  expect(note.getData().mentions?.[0]?.userId).toBe('u42')
})

test('PDF object menu uses the pointer hit slot with annotation crossings and rechecks layer locks at publication', context => {
  const { page, pdf, studio, units } = fixture(context.onTestFinished)
  const box = page.insertTextBox({ id: 'box', text: 'a', width: 80, height: 24 })
  page.insertAnnotation({ id: 'mark', annotationType: 'highlight' })
  const items = (blocked: boolean) => pdfObjectMenuItems(box.getData(), { unitId: pdf.getId(), pageId: page.getId(), index: 0,
    count: page.getElementOrder().length, editable: true, copy: true, imageBusy: false, locked: () => false,
    layerBlocked: index => blocked && page.getElementOrder()[index]?.layer === 'annotation' })
  expect(items(false).find(item => item.id === 'pdf.context.forward')!.disabled).toBe(false)
  expect(items(true).find(item => item.id === 'pdf.context.forward')!.disabled).toBe(true)
  const before = pdf.getRevision()
  const guard = units.captureSynchronizedUnit(pdf.getId()).guardWrite(() => {
    const lease = studio.acquireCommandLock([PDF_COMMANDS.moveContentObject], { id: 'hold', message: 'hold' }, { unitId: pdf.getId() })
    context.onTestFinished(() => lease.dispose())
  })
  expect(() => box.bringForward()).toThrow()
  guard.dispose()
  expect(pdf.getRevision()).toBe(before)
  expect(page.getElementOrder().map(slot => slot.id)).toEqual(['box', 'mark'])
})
