import { effectScope, ref, shallowRef } from 'vue'
import { describe, expect, it, vi } from 'vitest'
import { OfficeStudio } from '../src/api/office-studio.ts'
import { PDF_COMMANDS, pdfUnitsFor } from '../src/api/pdf-facade.ts'
import { bindPdfPointerLifetime } from '../src/components/pdf/pdf-pointer-lifetime.ts'
import { usePdfObjectPointer } from '../src/components/pdf/use-pdf-object-pointer.ts'
import { objectControlLayout, type PdfObjectTool } from '../src/components/pdf/pdf-content-interaction.ts'
import { normalizeContentObject, type PdfContentObject } from '../src/features/pdf/pdf-content-object-model.ts'
import { pdfPointerFixture } from './helpers/pdf-pointer-fixture.ts'

describe('PDF Univer 1.6.3 interaction alignment contracts', () => {
  it('consumes Escape during an active pointer gesture so it cancels only the drag', () => {
    const native = pdfPointerFixture()
    const cancel = vi.fn()
    const lifetime = bindPdfPointerLifetime(native.element, cancel, 7)
    try {
      const escape = Object.assign(new Event('keydown'), {
        key: 'Escape',
        isComposing: false,
        preventDefault: vi.fn(),
        stopPropagation: vi.fn(),
      })
      native.document.dispatchEvent(escape)
      expect(cancel).toHaveBeenCalledTimes(1)
      expect(escape.preventDefault).toHaveBeenCalledTimes(1)
      expect(escape.stopPropagation).toHaveBeenCalledTimes(1)
    } finally {
      lifetime.release()
    }
  })

  it('updates multiple content objects atomically in one revision and honors locks', () => {
    const studio = new OfficeStudio()
    try {
      const pdf = pdfUnitsFor(studio).create()
      const page = pdf.getPageByIndex(0)!
      const a = page.addContentObject({ kind: 'rectangle', bounds: [0.1, 0.1, 0.25, 0.25] })!
      const b = page.addContentObject({ kind: 'rectangle', bounds: [0.4, 0.4, 0.55, 0.55] })!
      const revisionBefore = pdf.getRevision()

      expect(page.updateContentObjects([
        { id: a, patch: { bounds: [0.15, 0.1, 0.3, 0.25] } },
        { id: b, patch: { bounds: [0.45, 0.4, 0.6, 0.55] } },
      ])).toBe(true)
      expect(pdf.getRevision()).toBe(revisionBefore + 1)
      const moved = page.getContentObjects()
      expect(moved.find(item => item.id === a)?.bounds[0]).toBeCloseTo(0.15)
      expect(moved.find(item => item.id === b)?.bounds[0]).toBeCloseTo(0.45)

      expect(pdf.undo()).toBe(true)
      const undone = page.getContentObjects()
      expect(undone.find(item => item.id === a)?.bounds[0]).toBeCloseTo(0.1)
      expect(undone.find(item => item.id === b)?.bounds[0]).toBeCloseTo(0.4)

      page.updateContentObject(b, { locked: true })
      const lockedRevision = pdf.getRevision()
      expect(page.updateContentObjects([
        { id: a, patch: { bounds: [0.2, 0.1, 0.35, 0.25] } },
        { id: b, patch: { bounds: [0.5, 0.4, 0.65, 0.55] } },
      ])).toBe(false)
      expect(pdf.getRevision()).toBe(lockedRevision)

      page.updateContentObject(b, { locked: false })
      const release = studio.acquireCommandLock([PDF_COMMANDS.updateContentObjects], { id: 'lock', message: 'locked' }, { unitId: pdf.getId() })
      try {
        expect(() => page.updateContentObjects([
          { id: a, patch: { bounds: [0.2, 0.1, 0.35, 0.25] } },
          { id: b, patch: { bounds: [0.5, 0.4, 0.65, 0.55] } },
        ])).toThrow(/locked/)
      } finally {
        release.dispose()
      }
    } finally {
      studio.dispose()
    }
  })

  it('toggles multi-select object membership on Ctrl/Meta/Shift+Click', () => {
    const first: PdfContentObject = { ...normalizeContentObject({ kind: 'rectangle', bounds: [0.1, 0.1, 0.3, 0.3] }), id: 'a', basisRotation: 0 }
    const second: PdfContentObject = { ...normalizeContentObject({ kind: 'rectangle', bounds: [0.5, 0.5, 0.7, 0.7] }), id: 'b', basisRotation: 0 }
    const objects = shallowRef<readonly PdfContentObject[]>([first, second])
    const selectedIds = shallowRef<readonly string[]>(['a'])
    const tool = ref<PdfObjectTool>('select-object')
    const native = pdfPointerFixture(() => ({ width: 400, height: 500 }))
    const select = vi.fn((id: string) => { selectedIds.value = id ? [id] : []; return true })
    const selectGroup = vi.fn((ids: readonly string[]) => { selectedIds.value = [...ids]; return true })
    const scope = effectScope()
    try {
      const pointer = scope.run(() => usePdfObjectPointer({
        tool: () => tool.value,
        transformLocked: () => false,
        objects: () => objects.value,
        selected: () => selectedIds.value.length === 1 ? objects.value.find(item => item.id === selectedIds.value[0]) : undefined,
        selection: () => objects.value.filter(item => selectedIds.value.includes(item.id)),
        controls: () => objectControlLayout(first.bounds, first.angle, 400, 500),
        owner: () => ({ unitId: 'pdf', userId: 'u' }),
        pageId: () => 'p1',
        revision: () => 1,
        rotation: () => 0,
        width: () => 400,
        height: () => 500,
        select,
        selectGroup,
        transform: vi.fn(),
        create: vi.fn(),
      }))!

      const event = (x: number, y: number, extra: Partial<PointerEvent> = {}) => ({
        clientX: 10 + x * 400, clientY: 20 + y * 500, pointerId: 7, pointerType: 'mouse', button: 0, isPrimary: true,
        ctrlKey: false, metaKey: false, shiftKey: false, preventDefault: vi.fn(), ...extra,
      }) as unknown as PointerEvent

      expect(pointer.start(event(0.6, 0.6, { ctrlKey: true }), native.element, { x: 0.6, y: 0.6 })).toBe(true)
      expect(selectGroup).toHaveBeenCalledWith(['a', 'b'])
      expect(selectedIds.value).toEqual(['a', 'b'])

      expect(pointer.start(event(0.2, 0.2, { shiftKey: true }), native.element, { x: 0.2, y: 0.2 })).toBe(true)
      expect(select).toHaveBeenLastCalledWith('b', false)
      expect(selectedIds.value).toEqual(['b'])
    } finally {
      scope.stop()
    }
  })
})
