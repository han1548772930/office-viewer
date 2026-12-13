import { effectScope, nextTick, ref, shallowRef, watch } from 'vue'
import { describe, expect, it, vi } from 'vitest'
import type { FPdf, PdfContentObject, PdfContentAutoFitLayout } from '../src/api/pdf-facade.ts'
import type { OfficeStudio } from '../src/api/office-studio.ts'
import type { PdfContentRecordLayout } from '../src/features/pdf/pdf-native-client.ts'
import type { PdfStructuredContent } from '../src/features/pdf/pdf-structured-content.ts'
import { normalizeContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import { usePdfInlineText } from '../src/components/pdf/use-pdf-inline-text.ts'
import { pdfTextRecordRuns, validatePdfTextRecordSelection } from '../src/features/pdf/pdf-structured-records.ts'

function fixture() {
  const body = { kind: 'paragraph' as const, blocks: [{ id: 'first', text: 'BeforeAfter', textStyle: { bold: true } }] }
  const object = shallowRef<PdfContentObject>({ ...normalizeContentObject({ kind: 'paragraph', bounds: [.1, .1, .7, .5], body }), id: 'object', basisRotation: 0 })
  const revision = ref(0), pageId = ref('p1'), allowed = ref(true), selected = ref('object'), locked = ref(false), userId = ref('author')
  let accept = true
  const patches: unknown[] = [], errors: unknown[] = [], focus = vi.fn()
  const requests: { body: PdfStructuredContent; signal: AbortSignal; resolve: (records: readonly PdfContentRecordLayout[]) => void; reject: (reason: unknown) => void }[] = []
  const fitRequests: { body: PdfStructuredContent; signal: AbortSignal; resolve: (layout: PdfContentAutoFitLayout) => void; reject: (reason: unknown) => void }[] = []
  const pdf = { can: () => allowed.value, getId: () => 'pdf', getRevision: () => revision.value,
    getPageById: () => ({ getGeometry: () => ({ width: 600, height: 800, rotation: 0 }) }),
    getContentLayout: (_page: string, _id: string, options: { signal: AbortSignal; body?: PdfStructuredContent }) =>
      new Promise<readonly PdfContentRecordLayout[]>((resolve, reject) => requests.push({ body: options.body ?? object.value.body!, signal: options.signal, resolve, reject })),
    getContentAutoFitLayout: (_page: string, _id: string, options: { signal: AbortSignal; body?: PdfStructuredContent }) =>
      new Promise<PdfContentAutoFitLayout>((resolve, reject) => fitRequests.push({ body: options.body ?? object.value.body!, signal: options.signal, resolve, reject })),
    updateContentObject: (_page: string, _id: string, patch: Partial<PdfContentObject>) => {
      if (!accept) return false
      patches.push(patch); object.value = { ...object.value, ...patch }; revision.value++; return true
    },
  } as unknown as FPdf
  const studio = { isDisposed: false, get currentUserId() { return userId.value }, getCommandDisabledReasons: () => locked.value ? [{ id: 'locked' }] : [] } as unknown as OfficeStudio
  const scope = effectScope()
  const editor = scope.run(() => usePdfInlineText({ pdf: () => pdf, studio: () => studio, pageId: () => pageId.value,
    revision: () => revision.value, selectedId: () => selected.value, allowed: () => allowed.value, focus, report: e => errors.push(e) }))!
  function resolve(index = requests.length - 1) {
    const request = requests[index]!, body = request.body
    const records = body.kind === 'paragraph' ? body.blocks : body.kind === 'table' ? body.cells : body.items
    request.resolve(records.map((record, index) => ({ id: record.id, bounds: [0, index / records.length, 1, (index + 1) / records.length] })))
  }
  return { editor, scope, pdf, studio, object, revision, pageId, selected, allowed, locked, userId, requests, fitRequests, resolve, patches, errors, focus, deny: () => { accept = false } }
}

// Flush the native preview Promise and the editor publication before assertions.
// Vue's single nextTick does not wait for both asynchronous layers.
async function settleLayout(): Promise<void> { await nextTick(); await nextTick() }

describe('PDF native record input sessions', () => {
  // Final-review drafts: no runtime validation has been executed.
  it('cancels the retained draft once and restores only its current content focus', async () => {
    const h = fixture()
    try {
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.change('Cancelled input')
      h.editor.cancel(); h.editor.cancel()
      expect(h.editor.draft.value).toBeUndefined()
      expect(h.focus).toHaveBeenCalledTimes(1)
      expect(h.patches).toHaveLength(0)
      expect(h.errors).toHaveLength(0)
    } finally { h.scope.stop() }
  })
  it.each(['page', 'selection', 'user', 'permission', 'dispose'] as const)
  ('does not restore a stale editor focus after %s changes before watcher cleanup', async change => {
    const h = fixture()
    try {
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.change('Old owner input')
      if (change === 'page') h.pageId.value = 'another-page'
      if (change === 'selection') h.selected.value = 'another-object'
      if (change === 'user') h.userId.value = 'another-user'
      if (change === 'permission') h.allowed.value = false
      if (change === 'dispose') h.scope.stop()
      h.editor.cancel()
      expect(h.focus).not.toHaveBeenCalled()
      expect(h.editor.draft.value).toBeUndefined()
      expect(h.patches).toHaveLength(0)
      await settleLayout()
      expect(h.errors).toHaveLength(0)
    } finally { h.scope.stop() }
  })
  it.each(['user', 'selection', 'page', 'permission', 'dispose'] as const)
  ('does not publish a captured draft when the edit provider changes its %s during authorization', async change => {
    const h = fixture()
    try {
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.change('Authorized by an old owner')
      vi.spyOn(h.pdf, 'can').mockImplementationOnce(() => {
        if (change === 'user') h.userId.value = 'another-user'
        if (change === 'selection') h.selected.value = 'another-object'
        if (change === 'page') h.pageId.value = 'another-page'
        if (change === 'permission') h.allowed.value = false
        if (change === 'dispose') h.scope.stop()
        return true
      })
      expect(h.editor.commit(true)).toBe(true)
      expect(h.patches).toHaveLength(0)
      expect(h.editor.draft.value).toBeUndefined()
      expect(h.focus).not.toHaveBeenCalled()
      expect(h.errors).toHaveLength(0)
    } finally { h.scope.stop() }
  })
  it.each(['user', 'selection', 'permission', 'revision'] as const)
  ('revalidates %s after the command-lock provider before creating content history', async change => {
    const h = fixture()
    try {
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.change('Old lock context input')
      vi.spyOn(h.studio, 'getCommandDisabledReasons').mockImplementationOnce(() => {
        if (change === 'user') h.userId.value = 'another-user'
        if (change === 'selection') h.selected.value = 'another-object'
        if (change === 'permission') h.allowed.value = false
        if (change === 'revision') h.revision.value++
        return []
      })
      h.locked.value = true
      expect(h.editor.commit(true)).toBe(true)
      expect(h.patches).toHaveLength(0)
      expect(h.editor.draft.value).toBeUndefined()
      expect(h.focus).not.toHaveBeenCalled()
      expect(h.errors).toHaveLength(0)
    } finally { h.scope.stop() }
  })
  it('does not format the old record when a command-lock provider switches the user', async () => {
    const h = fixture()
    try {
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.select(0, 6)
      const before = h.editor.draft.value?.body
      vi.spyOn(h.studio, 'getCommandDisabledReasons').mockImplementationOnce(() => {
        h.userId.value = 'another-user'
        return []
      })
      h.locked.value = true
      expect(h.editor.formatText({ italic: true })).toBe(false)
      expect(h.editor.draft.value?.body).toBe(before)
      expect(h.editor.insertionStyle.value).toBeUndefined()
      expect(h.patches).toHaveLength(0)
      await settleLayout()
      expect(h.editor.draft.value).toBeUndefined()
      expect(h.errors).toHaveLength(0)
    } finally { h.scope.stop() }
  })
  it('cancels a requested auto-fit commit without letting the late layout create history or refocus', async () => {
    const h = fixture()
    try {
      h.object.value = { ...h.object.value, autoFit: 'resizeShape', autoFitMinHeight: 320 }
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.change('Cancelled fitted input')
      expect(h.editor.commit(true)).toBe(false)
      const request = h.fitRequests[0]!
      h.editor.cancel()
      expect(request.signal.aborted).toBe(true)
      expect(h.focus).toHaveBeenCalledTimes(1)
      request.resolve({ bounds: [.1, .1, .7, .7], requiredHeight: 480, appliedHeight: 480,
        overflow: false, records: [{ id: 'first', bounds: [0, 0, 1, 1] }] })
      await settleLayout()
      expect(h.patches).toHaveLength(0)
      expect(h.editor.draft.value).toBeUndefined()
      expect(h.focus).toHaveBeenCalledTimes(1)
      expect(h.errors).toHaveLength(0)
    } finally { h.scope.stop() }
  })
  it('waits for an auto-fit preview and publishes text and frame in one edit', async () => {
    const h = fixture()
    try {
      h.object.value = { ...h.object.value, autoFit: 'resizeShape', autoFitMinHeight: 320 }
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.change('Expanded paragraph')
      expect(h.editor.commit()).toBe(false)
      expect(h.fitRequests).toHaveLength(1)
      expect(h.patches).toHaveLength(0)
      expect(h.editor.draft.value?.object.bounds).toEqual([.1, .1, .7, .5])
      h.fitRequests[0]!.resolve({ bounds: [.1, .1, .7, .7], requiredHeight: 480, appliedHeight: 480,
        overflow: false, records: [{ id: 'first', bounds: [0, 0, 1, 1] }] })
      await settleLayout()
      expect(h.patches).toEqual([expect.objectContaining({ bounds: [.1, .1, .7, .7],
        body: expect.objectContaining({ blocks: [expect.objectContaining({ text: 'Expanded paragraph' })] }) })])
      expect(h.revision.value).toBe(1)
      expect(h.editor.draft.value).toBeUndefined()
      expect(h.errors).toHaveLength(0)
    } finally { h.scope.stop() }
  })
  it.each(['selection', 'revision', 'permission', 'user', 'dispose'])('rejects a late auto-fit result after %s changes', async change => {
    const h = fixture()
    try {
      h.object.value = { ...h.object.value, autoFit: 'resizeShape', autoFitMinHeight: 320 }
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.change('Late paragraph'); expect(h.editor.commit()).toBe(false)
      const request = h.fitRequests[0]!
      if (change === 'selection') h.selected.value = 'another'
      if (change === 'revision') h.revision.value++
      if (change === 'permission') h.allowed.value = false
      if (change === 'user') h.userId.value = 'another'
      if (change === 'dispose') h.scope.stop()
      await nextTick()
      request.resolve({ bounds: [.1, .1, .7, .7], requiredHeight: 480, appliedHeight: 480,
        overflow: false, records: [{ id: 'first', bounds: [0, 0, 1, 1] }] })
      await settleLayout()
      expect(h.patches).toHaveLength(0)
      expect(h.editor.draft.value).toBeUndefined()
      expect(h.errors).toHaveLength(0)
    } finally { h.scope.stop() }
  })
  it('keeps an overflowing logical story when the final active record is clipped by the page', async () => {
    const h = fixture()
    try {
      h.object.value = { ...h.object.value, autoFit: 'resizeShape', autoFitMinHeight: 320 }
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.change('Overflowing paragraph'); expect(h.editor.commit()).toBe(false)
      h.fitRequests[0]!.resolve({ bounds: [.1, .1, .7, 1], requiredHeight: 1000, appliedHeight: 720, overflow: true, records: [] })
      await settleLayout()
      expect(h.patches).toHaveLength(1)
      expect(h.object.value.bounds).toEqual([.1, .1, .7, 1])
      expect(h.object.value.body).toMatchObject({ blocks: [{ text: 'Overflowing paragraph' }] })
      expect(h.revision.value).toBe(1)
      expect(h.errors).toHaveLength(0)
    } finally { h.scope.stop() }
  })
  it('does not cancel the pending first layout to satisfy a concurrent commit', async () => {
    const h = fixture()
    try {
      const opening = h.editor.start(h.object.value)
      expect(h.editor.commit()).toBe(false)
      expect(h.requests[0]!.signal.aborted).toBe(false)
      h.resolve()
      expect(await opening).toBe(true)
      expect(h.editor.draft.value?.value).toBe('BeforeAfter')
    } finally { h.scope.stop() }
  })
  it('publishes once even when a synchronous command listener requests another commit', async () => {
    const h = fixture()
    try {
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.change('Committed once')
      const update = h.pdf.updateContentObject.bind(h.pdf)
      let nested: boolean | undefined
      vi.spyOn(h.pdf, 'updateContentObject').mockImplementationOnce((...args) => {
        nested = h.editor.commit()
        return update(...args)
      })
      expect(h.editor.commit()).toBe(true)
      expect(nested).toBe(false)
      expect(h.patches).toHaveLength(1)
    } finally { h.scope.stop() }
  })

  it('opens a merged covered cell at its visible anchor and clears only that cell formatting in the draft', async () => {
    const h = fixture()
    try {
      h.object.value = { ...normalizeContentObject({ kind: 'table', bounds: [.1, .1, .7, .5], body: {
        kind: 'table', rowCount: 1, columnCount: 2, rowSizes: [30], columnSizes: [100, 100],
        theme: { styleId: 'dark' }, merges: [{ top: 0, left: 0, bottom: 0, right: 1 }], cells: [
          { id: 'anchor', text: 'Visible', style: { fill: '#123', bold: true, horizontalAlignment: 'right' } },
          { id: 'covered', text: 'Stored', style: { italic: true } },
        ],
      } }), id: 'object', basisRotation: 0 }
      const opening = h.editor.start(h.object.value, undefined, { row: 0, column: 1 })
      expect(h.editor.clearCellFormatting()).toBe(false)
      h.requests.at(-1)!.resolve([{ id: 'anchor', bounds: [0, 0, 1, 1] }])
      expect(await opening).toBe(true)
      expect(h.editor.draft.value?.recordId).toBe('anchor')
      h.editor.select(7, 7); h.editor.change('Visible input')
      h.editor.select(2, 5)
      expect(h.editor.clearCellFormatting()).toBe(true)
      expect(h.editor.selection.value).toEqual({ start: 2, end: 5 })
      expect(h.editor.draft.value?.body).toMatchObject({ rowSizes: [30], columnSizes: [100, 100], theme: { styleId: 'dark' },
        merges: [{ top: 0, left: 0, bottom: 0, right: 1 }], cells: [
          { id: 'anchor', text: 'Visible input', style: undefined }, { id: 'covered', text: 'Stored', style: { italic: true } },
        ] })
      expect(h.patches).toHaveLength(0)
      expect(h.editor.commit()).toBe(true)
      expect(h.patches).toHaveLength(1)
      expect(h.errors).toHaveLength(0)
    } finally { h.scope.stop() }
  })

  it('guards cell-format clearing during IME and command locks and leaves omitted alignment intact', async () => {
    const h = fixture()
    try {
      const paragraph = h.editor.start(h.object.value); h.resolve(); await paragraph
      expect(h.editor.clearCellFormatting()).toBe(false)
      h.editor.cancel()
      h.object.value = { ...normalizeContentObject({ kind: 'table', bounds: [.1, .1, .7, .5], body: {
        kind: 'table', rowCount: 1, columnCount: 1, rowSizes: [30], columnSizes: [100], merges: [],
        cells: [{ id: 'cell', text: 'Text', style: { horizontalAlignment: 'right', bold: true } }],
      } }), id: 'object', basisRotation: 0 }
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      const body = h.editor.draft.value?.body
      expect(h.editor.formatParagraph({})).toBe(true)
      expect(h.editor.draft.value?.body).toBe(body)
      h.editor.composition(true)
      expect(h.editor.clearCellFormatting()).toBe(false)
      h.editor.composition(false)
      h.locked.value = true; await nextTick()
      expect(h.editor.clearCellFormatting()).toBe(false)
      expect(h.editor.draft.value?.body).toBe(body)
      h.locked.value = false; await nextTick()
      expect(h.editor.clearCellFormatting()).toBe(true)
      const cleared = h.editor.draft.value?.body
      expect(h.editor.clearCellFormatting()).toBe(true)
      expect(h.editor.draft.value?.body).toBe(cleared)
      expect(h.editor.commit()).toBe(true)
      expect(h.patches).toHaveLength(1)
    } finally { h.scope.stop() }
  })

  it('rejects oversized UTF-8 cell input before changing body or selection and permits a subsequent valid edit', async () => {
    const h = fixture()
    try {
      h.object.value = { ...normalizeContentObject({ kind: 'table', bounds: [.1, .1, .7, .5], body: {
        kind: 'table', rowCount: 1, columnCount: 1, rowSizes: [30], columnSizes: [100], merges: [], cells: [{ id: 'cell', text: 'Text' }],
      } }), id: 'object', basisRotation: 0 }
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.select(0, 4)
      const retained = h.editor.draft.value
      h.editor.change('\u4e2d'.repeat(21846))
      expect(h.editor.draft.value).toBe(retained)
      expect(h.editor.selection.value).toEqual({ start: 0, end: 4 })
      expect(h.errors).toHaveLength(1)
      h.editor.change('Valid')
      expect(h.editor.commit()).toBe(true)
      expect(h.object.value.body).toMatchObject({ cells: [{ id: 'cell', text: 'Valid' }] })
      expect(h.patches).toHaveLength(1)
    } finally { h.scope.stop() }
  })

  it('retains pending formatting after rejected control-character input', async () => {
    const h = fixture()
    try {
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.formatText({ italic: true })
      const retained = h.editor.draft.value, pending = h.editor.insertionStyle.value
      h.editor.change('\u0000BeforeAfter')
      expect(h.editor.draft.value).toBe(retained)
      expect(h.editor.insertionStyle.value).toBe(pending)
      expect(h.errors).toHaveLength(1)
      h.editor.change('XBeforeAfter')
      expect(h.editor.draft.value?.body).toMatchObject({ blocks: [{ textRuns: [
        { start: 0, end: 1, textStyle: { bold: true, italic: true } }, { start: 1, end: 12, textStyle: { bold: true } },
      ] }] })
    } finally { h.scope.stop() }
  })

  it.each(['deleteContentBackward', 'deleteContentForward'])('uses native %s caret direction to delete the correct repeated styled character', async inputType => {
    const h = fixture()
    try {
      h.object.value = { ...h.object.value, body: { kind: 'paragraph', blocks: [{ id: 'first', text: 'aaaa', textRuns: [
        { start: 0, end: 2, textStyle: { bold: true } }, { start: 2, end: 4, textStyle: { italic: true } },
      ] }] } }
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.select(1, 1); h.editor.change('aaa', inputType)
      expect(h.editor.draft.value?.body).toMatchObject({ blocks: [{ textRuns: [
        { start: 0, end: 1, textStyle: { bold: true } }, { start: 1, end: 3, textStyle: { italic: true } },
      ] }] })
      const caret = inputType === 'deleteContentBackward' ? 0 : 1
      expect(h.editor.selection.value).toEqual({ start: caret, end: caret })
      expect(h.errors).toHaveLength(0)
    } finally { h.scope.stop() }
  })

  it('deletes a complete repeated emoji at the retained UTF-16 caret without losing the surviving style', async () => {
    const h = fixture()
    try {
      h.object.value = { ...h.object.value, body: { kind: 'paragraph', blocks: [{ id: 'first', text: '\u{1f642}\u{1f642}', textRuns: [
        { start: 0, end: 2, textStyle: { bold: true } }, { start: 2, end: 4, textStyle: { italic: true } },
      ] }] } }
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.select(2, 2); h.editor.change('\u{1f642}', 'deleteContentBackward')
      const body = h.editor.draft.value?.body
      if (body?.kind !== 'paragraph') throw new Error('Missing paragraph draft.')
      expect(pdfTextRecordRuns(body.blocks[0]!)).toMatchObject([{ start: 0, end: 2, textStyle: { italic: true } }])
      expect(h.editor.selection.value).toEqual({ start: 0, end: 0 })
      expect(h.errors).toHaveLength(0)
    } finally { h.scope.stop() }
  })

  it('resolves the IME bridge from the selected mixed run instead of a stale record default', async () => {
    const h = fixture()
    try {
      h.object.value = { ...h.object.value, body: { kind: 'paragraph', blocks: [{ id: 'first', text: 'ABCD',
        textStyle: { fontFamily: 'Stale', bold: true, underline: true }, textRuns: [
          { start: 0, end: 2, textStyle: { fontFamily: 'Courier', fontSize: 24, bold: false, underline: false, strikeout: true } },
          { start: 2, end: 4 },
        ],
      }] } }
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.select(0, 2)
      expect(h.editor.appearance.value).toMatchObject({ fontName: 'Courier', fontSize: 24, bold: false, underline: false, strikeout: true })
      h.editor.select(2, 4)
      expect(h.editor.appearance.value).toMatchObject({ fontName: h.object.value.fontName, fontSize: h.object.value.fontSize,
        bold: h.object.value.bold, underline: h.object.value.underline, strikeout: h.object.value.strikeout })
      h.editor.select(2, 2)
      expect(h.editor.appearance.value?.fontName).toBe('Courier')
      expect(h.errors).toHaveLength(0)
    } finally { h.scope.stop() }
  })

  it('shows cleared pending typography using object defaults and applies it only to the next insertion', async () => {
    const h = fixture()
    try {
      h.object.value = { ...h.object.value, body: { kind: 'paragraph', blocks: [{ id: 'first', text: 'BeforeAfter',
        textStyle: { fontFamily: 'Courier', fontSize: 24, bold: true, underline: true, strikeout: true, fill: '#f00' },
      }] } }
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.select(6, 6)
      const original = h.editor.draft.value?.body
      expect(h.editor.formatText({ fontFamily: undefined, fontSize: undefined, bold: undefined, underline: undefined,
        strikeout: undefined, fill: undefined })).toBe(true)
      expect(h.editor.draft.value?.body).toBe(original)
      expect(h.editor.appearance.value).toMatchObject({ fontName: h.object.value.fontName, fontSize: h.object.value.fontSize,
        bold: h.object.value.bold, underline: h.object.value.underline, strikeout: h.object.value.strikeout, textColor: h.object.value.textColor })
      h.editor.change('BeforeXAfter')
      const body = h.editor.draft.value?.body
      if (body?.kind !== 'paragraph') throw new Error('Missing paragraph draft.')
      const runs = pdfTextRecordRuns(body.blocks[0]!)
      expect(runs).toHaveLength(3)
      expect(runs[0]).toMatchObject({ start: 0, end: 6, textStyle: { bold: true, underline: true } })
      expect(runs[1]).toMatchObject({ start: 6, end: 7, textStyle: { bold: undefined, underline: undefined, strikeout: undefined } })
      expect(runs[2]).toMatchObject({ start: 7, end: 12, textStyle: { bold: true, underline: true } })
      expect(h.patches).toHaveLength(0)
      expect(h.editor.commit()).toBe(true)
      expect(h.patches).toHaveLength(1)
    } finally { h.scope.stop() }
  })


  it('formats only a live selection and its paragraph while keeping one final content update', async () => {
    const h = fixture()
    try {
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.select(6, 11)
      expect(h.editor.formatText({ italic: true, bold: false })).toBe(true)
      expect(h.editor.formatParagraph({ align: 'center' })).toBe(true)
      expect(h.editor.draft.value?.body).toMatchObject({ blocks: [{ id: 'first', text: 'BeforeAfter', style: { align: 'center' }, textRuns: [
        { start: 0, end: 6, textStyle: { bold: true } }, { start: 6, end: 11, textStyle: { italic: true, bold: false } },
      ] }] })
      expect(h.editor.selection.value).toEqual({ start: 6, end: 11 })
      expect(h.editor.layoutCurrent.value).toBe(false)
      expect(h.patches).toHaveLength(0)
      expect(h.editor.commit()).toBe(true)
      expect(h.patches).toHaveLength(1)
    } finally { h.scope.stop() }
  })

  it('keeps collapsed formatting pending and applies it only to sequential exact insertions', async () => {
    const h = fixture()
    try {
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.select(6, 6)
      const original = h.editor.draft.value?.body
      expect(h.editor.formatText({ bold: false, italic: true })).toBe(true)
      expect(h.editor.draft.value?.body).toBe(original)
      expect(h.editor.insertionStyle.value).toMatchObject({ bold: false, italic: true })
      expect(h.patches).toHaveLength(0)
      h.editor.change('BeforeXAfter')
      h.editor.change('BeforeXYAfter')
      expect(h.editor.selection.value).toEqual({ start: 8, end: 8 })
      expect(h.editor.draft.value?.body).toMatchObject({ blocks: [{ textRuns: [
        { start: 0, end: 6, textStyle: { bold: true } },
        { start: 6, end: 8, textStyle: { bold: false, italic: true } },
        { start: 8, end: 13, textStyle: { bold: true } },
      ] }] })
      h.editor.select(0, 0)
      expect(h.editor.insertionStyle.value).toBeUndefined()
      h.editor.change('ZBeforeXYAfter')
      expect(h.editor.draft.value?.body).toMatchObject({ blocks: [{ textRuns: [
        { start: 0, end: 7, textStyle: { bold: true } },
        { start: 7, end: 9, textStyle: { bold: false, italic: true } },
        { start: 9, end: 14, textStyle: { bold: true } },
      ] }] })
      expect(h.editor.commit()).toBe(true)
      expect(h.patches).toHaveLength(1)
    } finally { h.scope.stop() }
  })

  it('uses the retained selection to insert repeated text without moving a source style boundary', async () => {
    const h = fixture()
    try {
      h.object.value = { ...h.object.value, body: { kind: 'paragraph', blocks: [{ id: 'first', text: 'aaaa', textRuns: [
        { start: 0, end: 2, textStyle: { bold: true } }, { start: 2, end: 4, textStyle: { italic: true } },
      ] }] } }
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.select(1, 1); h.editor.change('aaaaa')
      expect(h.editor.draft.value?.body).toMatchObject({ blocks: [{ textRuns: [
        { start: 0, end: 3, textStyle: { bold: true } }, { start: 3, end: 5, textStyle: { italic: true } },
      ] }] })
      expect(h.editor.selection.value).toEqual({ start: 2, end: 2 })
      expect(h.errors).toHaveLength(0)
    } finally { h.scope.stop() }
  })

  it('publishes shortened text and a valid UTF-16 selection atomically for synchronous toolbar readers', async () => {
    const h = fixture()
    try {
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      const observed: { text: string; start: number; end: number }[] = []
      h.scope.run(() => watch(h.editor.draft, editing => {
        if (!editing) return
        const { start, end } = h.editor.selection.value
        validatePdfTextRecordSelection(editing.value, start, end)
        observed.push({ text: editing.value, start, end })
      }, { flush: 'sync' }))
      h.editor.select(0, 11); h.editor.change('A\u{1f642}')
      expect(h.editor.selection.value).toEqual({ start: 3, end: 3 })
      h.editor.select(1, 1); h.editor.change('\u{1f642}')
      expect(h.editor.selection.value).toEqual({ start: 0, end: 0 })
      expect(observed.at(-1)).toEqual({ text: '\u{1f642}', start: 0, end: 0 })
      expect(h.errors).toHaveLength(0)
    } finally { h.scope.stop() }
  })

  it('retains pending typography through an IME result and temporary command lock', async () => {
    const h = fixture()
    try {
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.select(6, 6); expect(h.editor.formatText({ italic: true })).toBe(true)
      h.editor.composition(true)
      expect(h.editor.formatText({ bold: false })).toBe(false)
      expect(h.editor.formatParagraph({ align: 'right' })).toBe(false)
      h.locked.value = true; await nextTick()
      h.editor.change('Before\u4e2d\u6587After'); h.editor.composition(false)
      expect(h.editor.commit()).toBe(false)
      expect(h.editor.draft.value?.body).toMatchObject({ blocks: [{ textRuns: [
        { start: 0, end: 6, textStyle: { bold: true } }, { start: 6, end: 8, textStyle: { bold: true, italic: true } },
        { start: 8, end: 13, textStyle: { bold: true } },
      ] }] })
      expect(h.editor.selection.value).toEqual({ start: 8, end: 8 })
      expect(h.editor.formatText({ bold: false })).toBe(false)
      h.locked.value = false; await nextTick()
      expect(h.editor.commit()).toBe(true)
      expect(h.patches).toHaveLength(1)
    } finally { h.scope.stop() }
  })

  it('carries pending formatting across Tab and Enter into an empty record without styling existing text', async () => {
    const h = fixture()
    try {
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.select(11, 11); h.editor.formatText({ italic: true, bold: false })
      h.editor.navigate('forward', 11, 11)
      expect(h.editor.formatText({ fontSize: 30 })).toBe(false)
      h.editor.select(0, 0)
      expect(h.editor.selection.value).toEqual({ start: 11, end: 11 })
      h.resolve(); await settleLayout()
      expect(h.editor.draft.value?.value).toBe('BeforeAfter\t')
      expect(h.editor.selection.value).toEqual({ start: 12, end: 12 })
      h.editor.split(12, 12); h.resolve(); await settleLayout()
      expect(h.editor.draft.value?.value).toBe('')
      expect(h.editor.insertionStyle.value).toMatchObject({ italic: true, bold: false })
      h.editor.change('Next')
      const body = h.editor.draft.value?.body
      expect(body?.kind).toBe('paragraph')
      if (body?.kind !== 'paragraph') throw new Error('Missing paragraph draft.')
      expect(pdfTextRecordRuns(body.blocks[0]!)).toMatchObject([
        { start: 0, end: 11, textStyle: { bold: true } }, { start: 11, end: 12, textStyle: { italic: true, bold: false } },
      ])
      expect(pdfTextRecordRuns(body.blocks[1]!)).toMatchObject([{ start: 0, end: 4, textStyle: { italic: true, bold: false } }])
      expect(h.editor.commit()).toBe(true)
      expect(h.patches).toHaveLength(1)
    } finally { h.scope.stop() }
  })

  it('maps table typography to the current cell and preserves its background and neighbors', async () => {
    const h = fixture()
    try {
      h.object.value = { ...normalizeContentObject({ kind: 'table', bounds: [.1, .1, .7, .5], body: {
        kind: 'table', rowCount: 1, columnCount: 2, rowSizes: [30], columnSizes: [100, 100], merges: [], cells: [
          { id: 'cell', text: 'First', style: { fill: '#00ff00', bold: true } }, { id: 'other', text: 'Other' },
        ],
      } }), id: 'object', basisRotation: 0 }
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.select(1, 3)
      expect(h.editor.formatText({ fill: '#ff0000', bold: false })).toBe(true)
      expect(h.editor.formatParagraph({ align: 'right' })).toBe(true)
      expect(h.editor.formatParagraph({ firstLineIndent: 10 })).toBe(false)
      expect(h.editor.draft.value?.body).toMatchObject({ cells: [
        { id: 'cell', text: 'First', style: { fill: [0, 1, 0], fontColor: [1, 0, 0], bold: false, horizontalAlignment: 'right' } },
        { id: 'other', text: 'Other' },
      ] })
      expect(h.patches).toHaveLength(0)
      expect(h.editor.commit()).toBe(true)
      expect(h.patches).toHaveLength(1)
    } finally { h.scope.stop() }
  })

  it('rejects invalid selection and format values without changing the retained draft', async () => {
    const h = fixture()
    try {
      h.object.value = { ...h.object.value, body: { kind: 'paragraph', blocks: [{ id: 'first', text: 'A\u{1f642}B' }] } }
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.select(1, 3)
      const editing = h.editor.draft.value
      h.editor.select(2, 2)
      expect(h.editor.draft.value).toBe(editing)
      expect(h.editor.formatText({ fontSize: 0 })).toBe(false)
      expect(h.editor.draft.value).toBe(editing)
      expect(h.editor.formatParagraph({ align: 'invalid' as 'left' })).toBe(false)
      expect(h.editor.draft.value).toBe(editing)
      expect(h.errors).toHaveLength(3)
      h.editor.select(0, 0); expect(h.editor.formatText({ italic: true })).toBe(true)
      expect(h.editor.commit()).toBe(true)
      expect(h.patches).toHaveLength(0)
    } finally { h.scope.stop() }
  })

  it('stores an empty record style and carries a new caret style across a split before retained text', async () => {
    const h = fixture()
    try {
      h.object.value = { ...h.object.value, body: { kind: 'paragraph', blocks: [{ id: 'first', text: '' }] } }
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      expect(h.editor.formatText({ fontFamily: 'Courier', bold: true })).toBe(true)
      expect(h.editor.draft.value?.body).toMatchObject({ blocks: [{ text: '', textStyle: { fontFamily: 'Courier', bold: true } }] })
      h.editor.change('LeftRight'); h.editor.select(4, 4)
      expect(h.editor.formatText({ italic: true, bold: false })).toBe(true)
      h.editor.split(4, 4); h.resolve(); await settleLayout()
      expect(h.editor.draft.value?.value).toBe('Right')
      h.editor.change('XRight')
      expect(h.editor.draft.value?.body).toMatchObject({ blocks: [
        { text: 'Left', textStyle: { fontFamily: 'Courier', bold: true } },
        { text: 'XRight', textRuns: [
          { start: 0, end: 1, textStyle: { fontFamily: 'Courier', bold: false, italic: true } },
          { start: 1, end: 6, textStyle: { fontFamily: 'Courier', bold: true } },
        ] },
      ] })
      expect(h.editor.commit()).toBe(true)
      expect(h.patches).toHaveLength(1)
    } finally { h.scope.stop() }
  })

  it('retains a draft and IME result through a temporary command lock and commits once after release', async () => {
    const h = fixture()
    try {
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.change('Retained'); h.editor.composition(true)
      h.locked.value = true; await nextTick()
      expect(h.editor.locked.value).toBe(true)
      expect(h.editor.commit()).toBe(false)
      h.editor.change('Retained中文'); h.editor.composition(false)
      expect(h.editor.commit()).toBe(false)
      expect(h.editor.draft.value?.value).toBe('Retained中文')
      expect(h.patches).toHaveLength(0)
      h.locked.value = false; await nextTick()
      expect(h.editor.commit()).toBe(true)
      expect(h.object.value.body).toMatchObject({ blocks: [{ text: 'Retained中文' }] })
      expect(h.patches).toHaveLength(1)
    } finally { h.scope.stop() }
  })

  it('joins split paragraphs at Backspace boundaries without publishing intermediate history', async () => {
    const h = fixture()
    try {
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      expect(h.editor.deleteBoundary('backward', 0)).toBe(false)
      expect(h.editor.navigate('backward', 0)).toBe(false)
      expect(h.editor.split(6, 6)).toBe(true)
      expect(h.editor.navigate('forward', 6)).toBe(false)
      h.resolve(); await settleLayout()
      h.editor.change('Second')
      h.editor.composition(true)
      const requests = h.requests.length
      expect(h.editor.deleteBoundary('backward', 0)).toBe(false)
      expect(h.requests).toHaveLength(requests)
      h.editor.composition(false)
      expect(h.editor.deleteBoundary('backward', 0)).toBe(true)
      expect(h.editor.commit()).toBe(false)
      h.resolve(); await settleLayout()
      expect(h.editor.draft.value).toMatchObject({ value: 'BeforeSecond', recordId: 'first', caret: 6 })
      expect(h.patches).toHaveLength(0)
      expect(h.editor.commit()).toBe(true)
      expect(h.patches).toHaveLength(1)
      expect(h.object.value.body).toMatchObject({ blocks: [{ id: 'first', text: 'BeforeSecond', textStyle: { bold: true } }] })
    } finally { h.scope.stop() }
  })
  it('merges different local styles into retained runs and publishes only the accepted draft', async () => {
    const h = fixture()
    try {
      h.object.value = { ...h.object.value, body: { kind: 'paragraph', blocks: [
        { id: 'first', text: 'Bold', textStyle: { bold: true } }, { id: 'second', text: 'Italic', textStyle: { italic: true } },
      ] } }
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.deleteBoundary('forward', 4)
      h.resolve(); await settleLayout()
      expect(h.errors).toHaveLength(0)
      expect(h.editor.draft.value?.value).toBe('BoldItalic')
      expect(h.editor.draft.value?.body).toMatchObject({ blocks: [{ id: 'first', textRuns: [
        { start: 0, end: 4, textStyle: { bold: true } }, { start: 4, end: 10, textStyle: { italic: true } },
      ] }] })
      expect(h.patches).toHaveLength(0)
      h.editor.change('BoldItalic!')
      expect(h.editor.commit()).toBe(true)
      expect(h.patches).toHaveLength(1)
      expect(h.object.value.body).toMatchObject({ blocks: [{ text: 'BoldItalic!', textRuns: [
        { start: 0, end: 4, textStyle: { bold: true } }, { start: 4, end: 11, textStyle: { italic: true } },
      ] }] })
    } finally { h.scope.stop() }
  })
  it('coalesces typing layout, rejects stale results, and leaves input and commit available', async () => {
    vi.useFakeTimers()
    const h = fixture()
    try {
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.change('One'); h.editor.change('Two')
      expect(h.editor.layoutCurrent.value).toBe(false)
      await vi.advanceTimersByTimeAsync(100)
      expect(h.requests).toHaveLength(2)
      expect(h.editor.busy.value).toBe(false)
      const pending = h.requests[1]!
      h.editor.change('Latest')
      expect(pending.signal.aborted).toBe(false)
      h.resolve(1); await settleLayout()
      expect(h.editor.draft.value?.value).toBe('Latest')
      expect(h.editor.layoutCurrent.value).toBe(false)
      await vi.advanceTimersByTimeAsync(100)
      h.requests[2]!.resolve([{ id: 'first', bounds: [0, 0, 1, .3], textBounds: [0, .1, 1, .3] }]); await settleLayout()
      expect(h.editor.textBounds.value).toEqual([0, .1, 1, .3])
      expect(h.editor.layoutCurrent.value).toBe(true)
      expect(h.editor.layout.value?.id).toBe('first')
      expect(h.editor.commit()).toBe(true)
      expect(h.patches).toHaveLength(1)
    } finally { h.scope.stop(); vi.useRealTimers() }
  })
  // Drafts for the unified validation phase: input remains local while one
  // native layout runs, then only the latest queued body may be published.
  it('keeps one layout in flight after the trailing typing timer fires', async () => {
    vi.useFakeTimers()
    const h = fixture()
    try {
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.change('First request')
      await vi.advanceTimersByTimeAsync(100)
      const first = h.requests[1]!
      h.editor.change('Intermediate'); h.editor.change('Newest input')
      await vi.advanceTimersByTimeAsync(100)
      expect(h.requests).toHaveLength(2)
      expect(first.signal.aborted).toBe(false)
      expect(h.editor.draft.value?.value).toBe('Newest input')
      expect(h.editor.busy.value).toBe(false)
      h.resolve(1); await settleLayout()
      expect(h.requests).toHaveLength(3)
      expect(h.requests[2]!.body).toMatchObject({ blocks: [{ text: 'Newest input' }] })
      expect(h.editor.layoutCurrent.value).toBe(false)
      h.resolve(2); await settleLayout()
      expect(h.editor.layoutCurrent.value).toBe(true)
      expect(h.editor.commit()).toBe(true)
      expect(h.patches).toHaveLength(1)
      expect(h.errors).toHaveLength(0)
    } finally { h.scope.stop(); vi.useRealTimers() }
  })
  it('discards an older layout error while keeping the latest input queued', async () => {
    vi.useFakeTimers()
    const h = fixture()
    try {
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.change('Older input')
      await vi.advanceTimersByTimeAsync(100)
      h.editor.change('Latest input')
      await vi.advanceTimersByTimeAsync(100)
      expect(h.requests).toHaveLength(2)
      h.requests[1]!.reject(new Error('The older layout failed'))
      await settleLayout()
      expect(h.errors).toHaveLength(0)
      expect(h.editor.draft.value?.value).toBe('Latest input')
      expect(h.requests).toHaveLength(3)
      expect(h.requests[2]!.body).toMatchObject({ blocks: [{ text: 'Latest input' }] })
      h.resolve(2); await settleLayout()
      expect(h.editor.layoutCurrent.value).toBe(true)
      expect(h.editor.commit()).toBe(true)
      expect(h.patches).toHaveLength(1)
    } finally { h.scope.stop(); vi.useRealTimers() }
  })
  it('keeps a current layout error visible and preserves the draft for retry', async () => {
    vi.useFakeTimers()
    const h = fixture()
    try {
      h.object.value = { ...h.object.value, autoFit: 'resizeShape', autoFitMinHeight: 320 }
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.change('Retained input')
      expect(h.editor.commit()).toBe(false)
      const reason = new Error('The current layout failed')
      h.fitRequests[0]!.reject(reason); await settleLayout()
      expect(h.errors).toEqual([reason])
      expect(h.editor.draft.value?.value).toBe('Retained input')
      expect(h.patches).toHaveLength(0)
      expect(h.editor.commit()).toBe(false)
      expect(h.fitRequests).toHaveLength(2)
      h.fitRequests[1]!.resolve({ bounds: [.1, .1, .7, .7], requiredHeight: 480, appliedHeight: 480,
        overflow: false, records: [{ id: 'first', bounds: [0, 0, 1, 1] }] })
      await settleLayout()
      expect(h.patches).toHaveLength(1)
      expect(h.revision.value).toBe(1)
    } finally { h.scope.stop(); vi.useRealTimers() }
  })
  it('flushes the latest auto-fit commit after an older preview without using its frame', async () => {
    vi.useFakeTimers()
    const h = fixture()
    try {
      h.object.value = { ...h.object.value, autoFit: 'resizeShape', autoFitMinHeight: 320 }
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.change('Old preview')
      await vi.advanceTimersByTimeAsync(100)
      expect(h.fitRequests).toHaveLength(1)
      h.editor.change('Latest committed text')
      expect(h.editor.commit()).toBe(false)
      expect(h.fitRequests[0]!.signal.aborted).toBe(false)
      h.fitRequests[0]!.resolve({ bounds: [.1, .1, .7, .55], requiredHeight: 360, appliedHeight: 360,
        overflow: false, records: [{ id: 'first', bounds: [0, 0, 1, 1] }] })
      await settleLayout()
      expect(h.fitRequests).toHaveLength(2)
      expect(h.patches).toHaveLength(0)
      expect(h.editor.draft.value?.object.bounds).toEqual([.1, .1, .7, .5])
      expect(h.fitRequests[1]!.body).toMatchObject({ blocks: [{ text: 'Latest committed text' }] })
      h.fitRequests[1]!.resolve({ bounds: [.1, .1, .7, .7], requiredHeight: 480, appliedHeight: 480,
        overflow: false, records: [{ id: 'first', bounds: [0, 0, 1, 1] }] })
      await settleLayout()
      expect(h.patches).toEqual([expect.objectContaining({ bounds: [.1, .1, .7, .7],
        body: expect.objectContaining({ blocks: [expect.objectContaining({ text: 'Latest committed text' })] }) })])
      expect(h.revision.value).toBe(1)
      expect(h.editor.draft.value).toBeUndefined()
      expect(h.errors).toHaveLength(0)
    } finally { h.scope.stop(); vi.useRealTimers() }
  })
  it('keeps resolved local typography when a collapsed caret adds only bold formatting', async () => {
    const h = fixture()
    try {
      h.object.value = { ...h.object.value, fontName: 'Helvetica', fontSize: 12, body: { kind: 'paragraph', blocks: [
        { id: 'first', text: 'Local text', textStyle: { fontFamily: 'Courier', fontSize: 28, fill: '#ff0000', italic: true } },
      ] } }
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.select(3, 3)
      expect(h.editor.formatText({ bold: true })).toBe(true)
      expect(h.editor.appearance.value).toMatchObject({ fontName: 'Courier', fontSize: 28, bold: true, italic: true, textColor: [1, 0, 0] })
      expect(h.patches).toHaveLength(0)
      h.editor.change('LocXal text')
      expect(h.editor.appearance.value?.fontSize).toBe(28)
      expect(h.editor.commit()).toBe(true)
      expect(h.patches).toHaveLength(1)
    } finally { h.scope.stop() }
  })
  it('shows a changed table text color before its old native layout is replaced', async () => {
    const h = fixture()
    try {
      h.object.value = { ...normalizeContentObject({ kind: 'table', bounds: [.1, .1, .7, .5], fontSize: 12,
        body: { kind: 'table', rowCount: 1, columnCount: 1, rowSizes: [1], columnSizes: [1], merges: [],
          defaultCellStyle: { fontFamily: 'Courier', fontSize: 28 },
          cells: [{ id: 'first', text: 'Cell text' }] } }), id: 'object', basisRotation: 0 }
      const opening = h.editor.start(h.object.value)
      h.requests[0]!.resolve([{ id: 'first', bounds: [0, 0, 1, 1], textBounds: [0, 0, 1, 1], textColor: [0, 0, 1] }])
      expect(await opening).toBe(true)
      expect(h.editor.appearance.value?.textColor).toEqual([0, 0, 1])
      expect(h.editor.formatText({ fill: '#ff0000' })).toBe(true)
      expect(h.editor.layoutCurrent.value).toBe(false)
      expect(h.editor.appearance.value).toMatchObject({ textColor: [1, 0, 0], fontName: 'Courier', fontSize: 28 })
      expect(h.patches).toHaveLength(0)
      expect(h.editor.commit()).toBe(true)
      expect(h.patches).toHaveLength(1)
      expect(h.errors).toHaveLength(0)
    } finally { h.scope.stop() }
  })
  it('exits an empty root list in place and keeps ordinary paragraph Tab text in the same transaction', async () => {
    const h = fixture()
    try {
      h.object.value = { ...normalizeContentObject({ kind: 'list', bounds: [.1, .1, .7, .5],
        body: { kind: 'list', listKind: 'ordered', preset: 'orderedDecimalDot', startNumber: 1, items: [{ id: 'empty', text: '', level: 0 }] } }), id: 'object', basisRotation: 0 }
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.split(0, 0); h.resolve(); await settleLayout()
      expect(h.editor.draft.value?.body).toMatchObject({ items: [{ id: 'empty', paragraph: true, level: 0 }] })
      h.editor.navigate('forward', 0); h.resolve(); await settleLayout()
      expect(h.editor.draft.value?.value).toBe('\t')
      expect(h.editor.draft.value?.recordId).toBe('empty')
      expect(h.patches).toHaveLength(0)
      expect(h.editor.commit()).toBe(true)
      expect(h.patches).toHaveLength(1)
    } finally { h.scope.stop() }
  })
  it('ends a reverted draft without creating history or blocking the next tool', async () => {
    const h = fixture()
    try {
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.change('Changed'); h.editor.change('BeforeAfter'); h.deny()
      expect(h.editor.commit()).toBe(true)
      expect(h.patches).toHaveLength(0)
      expect(h.editor.draft.value).toBeUndefined()
    } finally { h.scope.stop() }
  })
  it('inserts a Tab at the text selection instead of navigating to another paragraph', async () => {
    const h = fixture()
    try {
      const opening = h.editor.start(h.object.value); h.resolve(); await opening
      h.editor.navigate('forward', 6, 6); h.resolve(); await settleLayout()
      expect(h.editor.draft.value?.value).toBe('Before\tAfter')
      expect(h.editor.draft.value?.caret).toBe(7)
      expect(h.editor.draft.value?.recordId).toBe('first')
    } finally { h.scope.stop() }
  })
  it('opens an empty paragraph without publishing a record until the user changes it', async () => {
    const h = fixture()
    try {
      h.object.value = { ...h.object.value, body: { kind: 'paragraph', blocks: [] } }
      const opening = h.editor.start(h.object.value); h.resolve(); expect(await opening).toBe(true)
      expect(h.editor.draft.value?.value).toBe('')
      expect(h.editor.commit()).toBe(true)
      expect(h.patches).toHaveLength(0)
      const second = h.editor.start(h.object.value); h.resolve(); await second
      h.editor.change('New paragraph'); expect(h.editor.commit()).toBe(true)
      expect(h.object.value.body).toMatchObject({ blocks: [{ text: 'New paragraph' }] })
      expect(h.patches).toHaveLength(1)
    } finally { h.scope.stop() }
  })
  it('splits retained formatting in a draft, blocks IME publication and commits one transaction', async () => {
    const h = fixture()
    try {
      const opening = h.editor.start(h.object.value); h.resolve(); expect(await opening).toBe(true)
      h.editor.split(6, 6)
      expect(h.editor.commit()).toBe(false)
      expect(h.requests.at(-1)!.signal.aborted).toBe(false)
      h.resolve(); await settleLayout()
      expect(h.editor.draft.value?.value).toBe('After')
      expect(h.patches).toHaveLength(0)
      h.editor.change('中文')
      h.editor.composition(true)
      expect(h.editor.commit()).toBe(false)
      h.editor.composition(false)
      expect(h.editor.commit()).toBe(true)
      expect(h.patches).toHaveLength(1)
      expect(h.object.value.body).toMatchObject({ blocks: [{ text: 'Before', textStyle: { bold: true } }, { text: '中文', textStyle: { bold: true } }] })
    } finally { h.scope.stop() }
  })
  it('keeps a rejected draft and discards stale layout after page changes or disposal', async () => {
    const h = fixture()
    const opening = h.editor.start(h.object.value); h.resolve(); await opening
    h.editor.change('Retained'); h.deny()
    expect(h.editor.commit()).toBe(false)
    expect(h.editor.draft.value?.value).toBe('Retained')
    h.editor.split(3, 3)
    const request = h.requests.at(-1)!
    h.pageId.value = 'p2'; await nextTick()
    expect(request.signal.aborted).toBe(true)
    h.resolve(); await settleLayout()
    expect(h.editor.draft.value).toBeUndefined()
    const late = h.editor.start(h.object.value)
    h.scope.stop(); h.resolve()
    expect(await late).toBe(false)
    expect(h.patches).toHaveLength(0)
  })
})
