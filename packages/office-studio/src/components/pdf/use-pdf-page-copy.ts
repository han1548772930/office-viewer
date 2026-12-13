import { onScopeDispose, ref, shallowRef, watch } from 'vue'
import type { FPdf } from '../../api/pdf-facade.ts'
import type { OfficeStudio } from '../../api/office-studio.ts'

interface CopyContext {
  pdf: FPdf
  studio: OfficeStudio
  user: string
  revision: number
  pageId: string
  root: HTMLElement | undefined
  organizer: boolean
  scrollRequest: unknown
  zoom: unknown
  layout: unknown
}

interface CopyTask {
  context: CopyContext
  controller: AbortController
  viewCurrent: () => boolean
}

/** Own one cancellable UI request; the Facade owns its atomic content history. */
export function usePdfPageCopy(options: {
  context(): CopyContext
  captureView(): () => boolean
  enabled(): boolean
  current(): boolean
  prepare(): boolean
  clearError(): void
  report(reason: unknown): void
}) {
  const busy = ref(false)
  const warnings = shallowRef<readonly string[]>([])
  let active: CopyTask | undefined
  let warningOwner: CopyContext | undefined

  function sameView(context: CopyContext): boolean {
    const next = options.context()
    return context.pdf === next.pdf && context.studio === next.studio && context.user === next.user
      && !context.studio.isDisposed && context.pageId === next.pageId && context.root === next.root
      && context.root?.isConnected === true && context.organizer === next.organizer
      && context.root.ownerDocument.visibilityState !== 'hidden'
      && context.scrollRequest === next.scrollRequest && context.zoom === next.zoom && context.layout === next.layout
      && options.current() && context.pdf.can('view')
  }

  function cancel(): void {
    const task = active
    active = undefined
    busy.value = false
    task?.controller.abort()
  }

  watch(() => [options.context(), options.captureView(), options.enabled()] as const, () => {
    const task = active, context = options.context()
    if (!task) {
      if (warningOwner && (warningOwner.pdf !== context.pdf || warningOwner.studio !== context.studio || warningOwner.user !== context.user)) {
        warnings.value = []; warningOwner = undefined
      }
      return
    }
    if (!sameView(task.context)) { cancel(); warnings.value = []; return }
    // The native unit cancels stale work when revision changes. Retain this UI
    // owner until its outcome resolves so its own publication preserves feedback.
    if (context.pdf.getRevision() === task.context.revision && (!task.viewCurrent() || !options.enabled())) cancel()
  }, { flush: 'sync' })
  onScopeDispose(cancel)

  function copy(pageId: string): boolean {
    const before = options.context()
    if (active || !options.enabled() || !sameView(before) || !before.pdf.getPageById(pageId)
      || !options.prepare() || !sameView(before) || !options.enabled()) return false
    const context = options.context()
    const task: CopyTask = { context, controller: new AbortController(), viewCurrent: options.captureView() }
    active = task
    busy.value = true
    warnings.value = []
    options.clearError()
    void context.pdf.copyPageAsync(pageId, { signal: task.controller.signal }).then(result => {
      if (active !== task) return
      if (!result) { active = undefined; busy.value = false; return }
      if (!sameView(context) || options.context().revision !== context.revision + 1
        || context.pdf.getRevision() !== context.revision + 1) return
      warningOwner = context
      warnings.value = result.warnings
      active = undefined
      busy.value = false
      // pdfs-ui 1.6.3 `_copyPage` retains the active page and selection. Public
      // Facade callers receive the new ID and can choose their own navigation.
    }).catch(reason => {
      if (active === task && !task.controller.signal.aborted && sameView(context)
        && options.context().revision === context.revision && !(reason instanceof DOMException && reason.name === 'AbortError')) options.report(reason)
    }).finally(() => {
      if (active === task) { active = undefined; busy.value = false }
    })
    return true
  }
  return { copy, busy, warnings }
}
