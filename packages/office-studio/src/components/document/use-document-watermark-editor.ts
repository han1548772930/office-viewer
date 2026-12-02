import { computed, onActivated, onDeactivated, onMounted, onUnmounted, ref, shallowRef, watch } from 'vue'
import type { FDocument } from '../../api/facade'
import type { DocumentWatermarkEditorHandle } from '../../api/document-watermark-editors'
import type { DocumentModel } from '../../domain/model'
import type { DocumentWatermarkModel, DocumentWatermarkRule } from '../../domain/document-watermark'
import type { SheetWatermarkUser } from '../../domain/sheet-watermark'
import { resolveDocumentPermission, type DocumentPermissionContext } from '../../features/document/permissions/document-permissions'
import type { DocumentWatermarkDialogRequest } from './document-watermark-dialog-types'
import { documentSectionIds } from '../../features/document/services/section-header-footer'
import { documentWatermarkCommandState } from '../../features/document/watermark/document-watermark'
import { documentWatermarkRuleTargets } from '../../features/document/watermark/document-watermark-permissions'
import { normalizeDocumentWatermark } from '../../features/document/watermark/document-watermark-model'
import { prepareSheetWatermarkImage } from '../../features/sheet-watermark/sheet-watermark-io'
import { documentWatermarkForPage, documentWatermarkSourceParagraphs } from '../../features/document/watermark/document-watermark-placement'
import { documentWatermarkRulesForPage } from '../../features/document/watermark/document-watermark'
import { resolveDocumentBlockHost } from '../../features/document/services/document-block-host'
import { runText } from '../../features/document/model/document-model'
import type { DocumentLayout } from '../../features/document/layout/document-layout-types'

interface Pending { source: DocumentModel; api?: FDocument; revision?: number; history?: number; input?: number; request: DocumentWatermarkDialogRequest }
export function useDocumentWatermarkEditor(context: { model(): DocumentModel; api(): FDocument | undefined; permission(): DocumentPermissionContext;
  composing(): boolean; user(): SheetWatermarkUser; pageIndex(): number; layout?(): DocumentLayout | undefined; apply(value: DocumentWatermarkModel | null): void; focus(): void }) {
  const pending = shallowRef<Pending>(), busy = ref(false), error = ref('')
  let generation = 0, controller: AbortController | undefined, mounted = false, active = true, binding: DocumentWatermarkEditorHandle | undefined
  let closedOwner: { api?: FDocument; id?: string } | undefined
  const canView = () => resolveDocumentPermission(context.model().permissionRules ?? [], context.permission(), 'view',
    (context.model().watermark?.rules ?? []).flatMap(rule => documentWatermarkRuleTargets(context.model(), rule))).allowed
  const current = (state: Pending) => pending.value === state && active && state.source === context.model() && state.api === context.api()
    && (!state.api || state.revision === state.api.getModelRevision() && state.history === state.api.getHistoryGeneration()
      && state.input === state.api.getInputState()?.generation) && !context.composing()
  const readonlyReason = computed(() => {
    const state = pending.value
    if (!state) return ''
    if (!current(state)) return '文档或输入上下文已变化，请关闭后重新打开水印编辑器。'
    return documentWatermarkCommandState(context.model(), context.permission()).allowed ? '' : '当前范围没有编辑作者水印的权限。'
  })
  function cancel() {
    if (pending.value) closedOwner = { api: pending.value.api, id: pending.value.source.id }
    controller?.abort(); controller = undefined; pending.value = undefined; busy.value = false; error.value = ''
  }
  function closed() {
    const owner = closedOwner; closedOwner = undefined
    if (active && owner?.api === context.api() && owner?.id === context.model().id && !context.composing() && canView()) context.focus()
  }
  function open(): boolean {
    if (!active || context.composing() || pending.value || !canView()) return false
    const source = context.model(), api = context.api(), permission = context.permission()
    const sources: NonNullable<DocumentWatermarkDialogRequest['sources']> = []
    for (const sectionId of documentSectionIds(source)) for (const story of ['header', 'firstPageHeader', 'evenPageHeader'] as const) {
      const view = resolveDocumentBlockHost(source, { kind: 'story', sectionId, story })
      documentWatermarkSourceParagraphs(view.content.blocks ?? []).forEach((block, paragraphIndex) => {
        const text = runText(block.runs)
        sources.push({ sectionId, story, blockId: block.id, paragraphIndex, length: text.length, label: `${paragraphIndex + 1}. ${text.slice(0, 48) || '空段落'}` })
      })
    }
    const layout = context.layout?.(), page = layout?.pages[context.pageIndex()], resolvedPositions: NonNullable<DocumentWatermarkDialogRequest['resolvedPositions']> = {}
    const resolvePosition = (rule: DocumentWatermarkRule) => {
      const state = pending.value, currentLayout = context.layout?.()
      if (!state || state.source !== source || !current(state) || !currentLayout) return undefined
      const candidate: DocumentModel = { ...source, watermark: { version: 1, rules: [rule] } }, currentPage = currentLayout.pages[context.pageIndex()]
      const target = currentPage && documentWatermarkRulesForPage(candidate, currentPage, undefined, currentLayout.pages).length ? currentPage
        : currentLayout.pages.find(page => documentWatermarkRulesForPage(candidate, page, undefined, currentLayout.pages).length)
      if (!target) return undefined
      const watermark = documentWatermarkForPage(source, rule, target, currentLayout), profile = watermark.type === 'image' ? watermark.config.image! : watermark.type === 'text' ? watermark.config.text! : watermark.config.userInfo!
      return { x: profile.x, y: profile.y }
    }
    if (layout) for (const rule of source.watermark?.rules ?? []) {
      const targetPage = page && documentWatermarkRulesForPage(source, page, undefined, layout.pages).some(candidate => candidate.id === rule.id) ? page
        : layout.pages.find(page => documentWatermarkRulesForPage(source, page, undefined, layout.pages).some(candidate => candidate.id === rule.id))
      if (!targetPage) continue
      const watermark = documentWatermarkForPage(source, rule, targetPage, layout), profile = watermark.type === 'image' ? watermark.config.image! : watermark.type === 'text' ? watermark.config.text! : watermark.config.userInfo!
      Object.defineProperty(resolvedPositions, rule.id, { value: { x: profile.x, y: profile.y }, enumerable: true })
    }
    const request: DocumentWatermarkDialogRequest = { key: ++generation, watermark: source.watermark ? normalizeDocumentWatermark(source.watermark) : { version: 1, rules: [] },
      sections: documentSectionIds(source).map((id, index) => ({ id, label: `第 ${index + 1} 节` })),
      page: { width: page?.width ?? source.page.width, height: page?.height ?? source.page.height, index: context.pageIndex() }, userId: permission.userId, user: context.user(), sources, resolvedPositions, resolvePosition }
    pending.value = { source, api, revision: api?.getModelRevision(), history: api?.getHistoryGeneration(), input: api?.getInputState()?.generation, request }
    error.value = ''; return true
  }
  async function apply(value: DocumentWatermarkModel): Promise<void> {
    const state = pending.value
    if (!state || busy.value || readonlyReason.value) return
    const task = controller = new AbortController()
    busy.value = true; error.value = ''
    const assertCurrent = () => {
      if (task.signal.aborted || !current(state)) throw new DOMException('文档水印编辑已取消或上下文失效。', 'AbortError')
      if (!documentWatermarkCommandState(context.model(), context.permission()).allowed) throw new Error('作者水印编辑权限已变化。')
    }
    try {
      const next = normalizeDocumentWatermark(value)
      for (const rule of next.rules) {
        assertCurrent()
        rule.watermark = await prepareSheetWatermarkImage(rule.watermark, { signal: task.signal, current: () => current(state) })
      }
      assertCurrent()
      context.apply(next.rules.length ? next : null)
      if (pending.value === state) cancel()
    } catch (reason) { if (pending.value === state) error.value = reason instanceof Error ? reason.message : '作者水印保存失败。' }
    finally { if (controller === task) { controller = undefined; busy.value = false } }
  }
  const request = computed(() => pending.value?.request ?? null)
  function syncBinding() {
    binding?.dispose(); binding = undefined
    if (mounted && active) binding = context.api()?.bindWatermarkEditor({ open, cancel })
  }
  watch(context.api, syncBinding)
  watch([context.model, context.composing, context.permission], () => {
    if (pending.value && !canView()) cancel()
    else if (pending.value && !current(pending.value)) controller?.abort()
  }, { deep: true })
  onMounted(() => { mounted = true; syncBinding() })
  onActivated(() => { active = true; syncBinding() })
  onDeactivated(() => { active = false; binding?.dispose(); binding = undefined; cancel() })
  onUnmounted(() => { mounted = false; binding?.dispose(); binding = undefined; cancel() })
  return { request, busy, error, readonlyReason, open, apply, cancel, closed }
}
