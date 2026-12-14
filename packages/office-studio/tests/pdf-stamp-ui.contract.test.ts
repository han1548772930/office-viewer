// Deferred native annotation/history and composable ownership contracts.
import { effectScope, nextTick, ref } from 'vue'
import { expect, test, vi } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { PDF_COMMANDS, pdfUnitsFor } from '../src/api/pdf-facade.ts'
import { PDF_CUSTOM_TEXT_STAMP, validPdfStampText } from '../src/features/pdf/pdf-stamps.ts'
import { usePdfAnnotations } from '../src/components/pdf/use-pdf-annotations.ts'
import { appendMentionMembers, insertPdfMention, pdfMentionQuery, pdfMentionTargets } from '../src/features/pdf/pdf-annotation-mentions.ts'

test('mention lookup preserves code points and suppresses conflicting identities across pages', () => {
  const name = '😀'.repeat(128)
  expect(pdfMentionQuery('@' + name, 257, [])).toEqual({ start: 0, search: name })
  expect(pdfMentionQuery('@' + name, 256, [])).toBeUndefined()
  const member = { userId: 'id', displayName: 'Li', external: false, available: true, role: 1 as const }
  const users = new Map()
  expect(appendMentionMembers(users, [member, member])).toEqual([member])
  expect(appendMentionMembers(users, [{ ...member, displayName: 'Lee' }])).toEqual([])
  expect(appendMentionMembers(users, [member])).toEqual([])
})

function fixture(cleanup: (callback: () => void) => void) {
  const studio = new OfficeStudio({ currentUserId: 'stamp-owner' }), pdf = pdfUnitsFor(studio).create({ width: 240, height: 320 })
  const page = ref(pdf.getPages()[0]!), revision = ref(pdf.getRevision()), editable = ref(true), visible = ref(true)
  const mode = ref<import('../src/features/pdf/pdf-annotation-model.ts').PdfAnnotationKind | null>(null)
  const cleared = vi.fn(), restored = vi.fn(), report = vi.fn(), scope = effectScope()
  const subscription = pdf.subscribe(() => {
    revision.value = pdf.getRevision()
    page.value = pdf.getPages().find(target => target.id === page.value.id) ?? pdf.getPages()[0]!
  })
  const annotation = scope.run(() => usePdfAnnotations({ pdf: () => pdf, studio: () => studio, page: () => page.value,
    revision, editable, mode, visible: () => visible.value, rectangles: () => [], clearSelection: cleared,
    activateSelect: () => {}, focus: () => {}, captureFocus: () => () => restored(), report }))!
  cleanup(() => { scope.stop(); subscription.dispose(); studio.dispose() })
  return { studio, pdf, page, revision, editable, visible, mode, annotation, cleared, restored, report, scope }
}

test('first mention on a new or existing note survives submit and history with the selected account', context => {
  const f = fixture(context.onTestFinished)
  const first = insertPdfMention('😀 @Li', [], 3, 6, { userId: 'one', displayName: 'Li' })
  f.mode.value = 'text'
  f.annotation.placeNote([.4, .4])
  f.annotation.submit(f.annotation.dialog.value!.style, first.content, first.mentions)
  const note = f.pdf.getAnnotations(f.page.value.id)[0]!
  expect(note.mentions).toEqual(first.mentions)
  expect(Array.from(pdfMentionTargets(f.pdf.getPages(), 'one').values())).toEqual([{ pageId: f.page.value.id, annotationId: note.id }])
  expect(f.annotation.edit(note)).toBe(true)
  f.annotation.submit(f.annotation.dialog.value!.style, 'plain', [])
  expect(pdfMentionTargets(f.pdf.getPages(), 'one').size).toBe(0)
  const second = insertPdfMention('plain', [], 5, 5, { userId: 'two', displayName: 'Li' })
  expect(f.annotation.edit(f.pdf.getAnnotations(f.page.value.id)[0]!)).toBe(true)
  f.annotation.submit(f.annotation.dialog.value!.style, second.content, second.mentions)
  expect(pdfMentionTargets(f.pdf.getPages(), 'two').size).toBe(1)
  expect(pdfMentionTargets(f.pdf.getPages(), 'one').size).toBe(0)
  expect(f.pdf.undo()).toBe(true)
  expect(pdfMentionTargets(f.pdf.getPages(), 'two').size).toBe(0)
  expect(f.pdf.redo()).toBe(true)
  expect(f.pdf.getAnnotations(f.page.value.id)[0]?.mentions).toEqual(second.mentions)
})

test('a valid stamp publishes one native annotation and restores only its current selection', async context => {
  const f = fixture(context.onTestFinished), revision = f.pdf.getRevision()
  expect(f.annotation.placeStamp([.5, .5], 'SB_Draft')).toBe(true)
  const stamp = f.pdf.getAnnotations(f.page.value.id)[0]!
  expect(stamp).toMatchObject({ kind: 'stamp', stampName: 'SB_Draft', author: 'stamp-owner' })
  expect(f.annotation.selected.value?.id).toBe(stamp.id)
  expect(f.annotation.lastStamp.value).toBe('SB_Draft')
  expect(f.pdf.getRevision()).toBe(revision + 1)
  await nextTick()
  expect(f.cleared).toHaveBeenCalledTimes(1); expect(f.restored).toHaveBeenCalledTimes(1)
  expect(f.pdf.undo()).toBe(true)
  expect(f.pdf.getAnnotations(f.page.value.id)).toHaveLength(0)
  expect(f.pdf.canUndo()).toBe(false)
  expect(f.pdf.redo()).toBe(true)
  expect(f.pdf.getAnnotations(f.page.value.id)).toEqual([stamp])
  expect(f.report).not.toHaveBeenCalled()
})

test.for(['nonfinite', 'outside', 'empty-page', 'permission', 'hidden', 'lock'] as const)
('a refused %s stamp preserves the active tool, last preset and native history', (reason, context) => {
  const f = fixture(context.onTestFinished), revision = f.pdf.getRevision(), pageId = f.page.value.id
  f.mode.value = 'ink'
  if (reason === 'empty-page') f.page.value = { ...f.page.value, width: 0 }
  if (reason === 'permission') f.editable.value = false
  if (reason === 'hidden') f.visible.value = false
  if (reason === 'lock') {
    const lock = f.studio.acquireCommandLock([PDF_COMMANDS.addAnnotation], { id: 'stamp-locked', message: 'Locked' }, { unitId: f.pdf.getId() })
    context.onTestFinished(() => lock.dispose())
  }
  // Revocation may stop the old tool through its own watcher; placement adds no further change.
  const mode = f.mode.value
  const point = reason === 'nonfinite' ? [NaN, .5] as const : reason === 'outside' ? [1.01, .5] as const : [.5, .5] as const
  expect(f.annotation.placeStamp(point, 'SB_Draft')).toBe(false)
  expect(f.pdf.getRevision()).toBe(revision)
  expect(f.pdf.getAnnotations(pageId)).toHaveLength(0)
  expect(f.pdf.canUndo()).toBe(false)
  expect(f.mode.value).toBe(mode)
  expect(f.annotation.lastStamp.value).toBe('D_Approved')
  expect(f.cleared).not.toHaveBeenCalled(); expect(f.restored).not.toHaveBeenCalled(); expect(f.report).not.toHaveBeenCalled()
})

test.for(['revision', 'tool', 'dialog'] as const)
('native publication followed by a newer %s leaves that interaction intact', async (reason, context) => {
  const f = fixture(context.onTestFinished), revision = f.pdf.getRevision()
  f.mode.value = 'ink'
  let reentered = false
  const subscription = f.pdf.subscribe(() => {
    if (reentered) return
    reentered = true
    if (reason === 'revision') f.pdf.insertPage(1)
    else if (reason === 'tool') f.mode.value = 'text'
    else expect(f.annotation.settings()).toBe(true)
  })
  context.onTestFinished(() => subscription.dispose())
  expect(f.annotation.placeStamp([.5, .5], 'SB_Draft')).toBe(true)
  await nextTick()
  expect(f.pdf.getAnnotations(f.page.value.id)).toHaveLength(1)
  expect(f.pdf.getRevision()).toBe(revision + (reason === 'revision' ? 2 : 1))
  expect(f.mode.value).toBe(reason === 'tool' ? 'text' : 'ink')
  expect(f.annotation.lastStamp.value).toBe('D_Approved')
  expect(f.annotation.selected.value).toBeUndefined()
  expect(f.annotation.dialog.value === undefined).toBe(reason !== 'dialog')
  expect(f.cleared).not.toHaveBeenCalled(); expect(f.restored).not.toHaveBeenCalled()
})

test('scope disposal cancels queued focus and further authoring without undoing a committed stamp', async context => {
  const f = fixture(context.onTestFinished)
  expect(f.annotation.placeStamp([.5, .5], 'SB_Draft')).toBe(true)
  const revision = f.pdf.getRevision()
  f.scope.stop(); await nextTick()
  expect(f.restored).not.toHaveBeenCalled()
  expect(f.annotation.selected.value).toBeUndefined()
  expect(f.annotation.panelOpen.value).toBe(false)
  expect(f.annotation.placeStamp([.5, .5], 'D_Approved')).toBe(false)
  expect(f.pdf.getRevision()).toBe(revision)
  expect(f.pdf.getAnnotations(f.page.value.id)).toHaveLength(1)
})


test('custom stamps recheck both command locks and edit the label through native history', context => {
  const { annotation, pdf, page, studio } = fixture(context.onTestFinished)
  const pageId = page.value.id
  expect(annotation.placeStamp([.4, .5], PDF_CUSTOM_TEXT_STAMP)).toBe(true)
  const style = annotation.dialog.value!.style
  for (const command of ['pdf.ui.annotation-stamp', PDF_COMMANDS.addAnnotation]) {
    const lock = studio.acquireCommandLock([command], { id: 'pending-stamp', message: 'Locked' }, { unitId: pdf.getId() })
    expect(annotation.submitLocked.value).toBe(true)
    annotation.submit(style, '审批 A')
    expect(pdf.canUndo()).toBe(false)
    expect(annotation.dialog.value?.input?.stampName).toBe(PDF_CUSTOM_TEXT_STAMP)
    lock.dispose()
  }
  annotation.submit(style, '审批 A')
  const stamp = pdf.getAnnotations(pageId)[0]!
  expect(stamp).toMatchObject({ content: '审批 A', stampName: PDF_CUSTOM_TEXT_STAMP })
  expect(annotation.edit(stamp)).toBe(true)
  annotation.submit(style, '审批 B')
  expect(pdf.getAnnotations(pageId)[0]?.content).toBe('审批 B')
  expect(pdf.undo()).toBe(true)
  expect(pdf.getAnnotations(pageId)).toEqual([stamp])
  expect(pdf.redo()).toBe(true)
  expect(pdf.getAnnotations(pageId)[0]?.content).toBe('审批 B')
})

test('custom stamp labels count scalar values and reject invalid facade writes atomically', context => {
  const { pdf, page } = fixture(context.onTestFinished)
  const revision = pdf.getRevision()
  expect(validPdfStampText('😀'.repeat(127))).toBe(true)
  for (const content of [' ', 'a\nb', 'a\u2028b', '\ud800', '😀'.repeat(128)]) {
    expect(() => pdf.addAnnotation(page.value.id, { kind: 'stamp', stampName: PDF_CUSTOM_TEXT_STAMP,
      bounds: [.1, .2, .5, .3], content })).toThrow()
  }
  expect(pdf.getRevision()).toBe(revision)
  expect(pdf.getAnnotations(page.value.id)).toHaveLength(0)
})
