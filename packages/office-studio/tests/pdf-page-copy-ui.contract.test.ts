import { effectScope, nextTick, ref } from 'vue'
import { expect, test } from 'vitest'
import type { FPdf } from '../src/api/pdf-facade.ts'
import type { OfficeStudio } from '../src/api/office-studio.ts'
import type { PdfCopyPageOutcome } from '../src/features/pdf/pdf-page-copy.ts'
import { usePdfPageCopy } from '../src/components/pdf/use-pdf-page-copy.ts'

function fixture() {
  const scope = effectScope(), revision = ref(0), pageId = ref('first'), allowed = ref(true), view = ref(0)
  const body = {}, trigger = {}, document = { activeElement: trigger, body, visibilityState: 'visible' }
  const root = { isConnected: true, ownerDocument: document } as unknown as HTMLElement
  const requests: { signal: AbortSignal; resolve(value: PdfCopyPageOutcome | null): void }[] = []
  let nativeRevision = 0
  const pdf = { can: () => allowed.value, getRevision: () => nativeRevision, getPageById: () => ({}),
    copyPageAsync: (_pageId: string, options: { signal: AbortSignal }) => new Promise<PdfCopyPageOutcome | null>(resolve => { requests.push({ signal: options.signal, resolve }) }),
  } as unknown as FPdf
  const studio = { currentUserId: 'author', isDisposed: false } as unknown as OfficeStudio
  const errors: unknown[] = []
  const copy = scope.run(() => usePdfPageCopy({
    context: () => ({ pdf, studio, user: 'author', revision: revision.value, pageId: pageId.value, root,
      organizer: false, scrollRequest: 0, zoom: 100, layout: 'continuous' }),
    captureView: () => { const before = view.value; return () => view.value === before },
    enabled: () => allowed.value, current: () => true, prepare: () => true,
    clearError: () => {}, report: reason => errors.push(reason),
  }))!
  return { scope, copy, revision, pageId, allowed, view, document, requests, errors,
    nativePublish: () => { nativeRevision++ },
    finish: () => { revision.value++; requests[0]!.resolve({ pageId: 'duplicate', warnings: ['COPY_TAG_STRUCTURE_REQUIRES_REVIEW'] }) },
  }
}

test('the UI accepts one copy and preserves its owner through synchronous native publication', async context => {
  const h = fixture()
  context.onTestFinished(() => h.scope.stop())
  expect(h.copy.copy('first')).toBe(true)
  expect(h.copy.copy('first')).toBe(false)
  expect(h.copy.busy.value).toBe(true)
  h.nativePublish()
  h.view.value++ // A content listener runs before the UI revision ref refreshes.
  expect(h.requests[0]!.signal.aborted).toBe(false)
  h.finish()
  await nextTick()
  expect(h.pageId.value).toBe('first')
  expect(h.copy.warnings.value).toEqual(['COPY_TAG_STRUCTURE_REQUIRES_REVIEW'])
  expect(h.copy.busy.value).toBe(false)
  expect(h.errors).toEqual([])
})

test('successful background copying leaves a newly focused input alone', async context => {
  const h = fixture()
  context.onTestFinished(() => h.scope.stop())
  expect(h.copy.copy('first')).toBe(true)
  const input = {}
  h.document.activeElement = input // Another input acquired focus during native work.
  h.nativePublish(); h.finish()
  await nextTick()
  expect(h.pageId.value).toBe('first')
  expect(h.document.activeElement).toBe(input)
  expect(h.copy.warnings.value).toEqual(['COPY_TAG_STRUCTURE_REQUIRES_REVIEW'])
  expect(h.copy.busy.value).toBe(false)
})

test.each(['page', 'view', 'permission', 'dispose'] as const)('a %s change cancels the UI request and ignores its late completion', async (change, context) => {
  const h = fixture()
  context.onTestFinished(() => h.scope.stop())
  expect(h.copy.copy('first')).toBe(true)
  if (change === 'page') h.pageId.value = 'other'
  else if (change === 'view') h.view.value++
  else if (change === 'permission') h.allowed.value = false
  else h.scope.stop()
  expect(h.requests[0]!.signal.aborted).toBe(true)
  expect(h.copy.busy.value).toBe(false)
  h.nativePublish(); h.finish()
  await nextTick()
  expect(h.pageId.value).toBe(change === 'page' ? 'other' : 'first')
  expect(h.copy.warnings.value).toEqual([])
  expect(h.errors).toEqual([])
})

test('a vetoed native command releases UI busy state without changing focus or warnings', async context => {
  const h = fixture()
  context.onTestFinished(() => h.scope.stop())
  expect(h.copy.copy('first')).toBe(true)
  h.requests[0]!.resolve(null)
  await nextTick(); await nextTick()
  expect(h.copy.busy.value).toBe(false)
  expect(h.pageId.value).toBe('first')
  expect(h.copy.warnings.value).toEqual([])
})
