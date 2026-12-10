import { computed, onScopeDispose, ref, shallowRef, watch, type Ref } from 'vue'
import type { FPdf } from '../../api/pdf-facade.ts'
import type { PdfSearchMatch } from '../../features/pdf/pdf-native-client.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import type { PdfRasterQueue } from './pdf-raster-queue.ts'

type SearchOutcome = Awaited<ReturnType<FPdf['search']>>
export type PdfFindRectangle = SearchOutcome['matches'][number]['rectangles'][number]

export function firstPdfFindHit(
  matches: readonly Pick<PdfSearchMatch, 'pageId'>[], pages: readonly Pick<PdfPage, 'id'>[], currentId: string, direction: 1 | -1,
): number {
  const pageOrder = new Map(pages.map((page, index) => [page.id, index]))
  const current = pageOrder.get(currentId)
  const first = direction === 1 ? 0 : matches.length - 1
  if (current === undefined) return first
  for (let index = first; index >= 0 && index < matches.length; index += direction) {
    const position = pageOrder.get(matches[index]!.pageId)
    if (position !== undefined && (position - current) * direction >= 0) return index
  }
  return first
}

export function usePdfFind(
  document: () => FPdf, revision: Ref<number>, canView: Ref<boolean>, currentUser: () => string,
  currentId: Ref<string>, queue: PdfRasterQueue, navigate: (id: string) => boolean, canEdit: Ref<boolean>,
  replacementAllowed: (scope: 'page' | 'document') => boolean = () => true,
) {
  const open = ref(false)
  const replaceOpen = ref(false)
  const query = ref('')
  const replacement = ref('')
  const matchCase = ref(false)
  const wholeWord = ref(false)
  const outcome = shallowRef<SearchOutcome>()
  const index = ref(-1), selectionRequest = ref(0)
  let choiceEpoch = 0
  const busy = ref(false)
  const error = ref('')
  const replacing = ref(false)
  const replaced = ref<number>()
  const replaceError = ref('')
  const match = computed(() => outcome.value?.matches[index.value])
  const hasDocumentHits = computed(() => !!outcome.value?.matches.length)
  // In a truncated preview, absence from the result list does not prove a page has no matches.
  const hasPageHits = computed(() => !!currentId.value && hasDocumentHits.value && (outcome.value!.truncated
    || outcome.value!.matches.some(hit => hit.pageId === currentId.value)))
  const rectangles = computed(() => {
    const selected = match.value
    return selected && selected.pageId === currentId.value ? selected.rectangles : undefined
  })
  let timer: ReturnType<typeof setTimeout> | undefined
  let pending: AbortController | undefined
  const replacementScope = ref<'page' | 'document'>()
  let replacementPage: string | undefined
  let pendingReplacement: AbortController | undefined

  function clear(): void {
    if (timer !== undefined) clearTimeout(timer)
    timer = undefined
    pending?.abort()
    pending = undefined
    outcome.value = undefined
    index.value = -1
    busy.value = false
    error.value = ''
  }

  function choose(position: number): boolean {
    const epoch = ++choiceEpoch, result = outcome.value, next = result?.matches[position]
    if (!next || !canView.value || !document().can('view')) return false
    const pdf = document(), fromRevision = revision.value, user = currentUser()
    if (pdf.getRevision() !== fromRevision || !navigate(next.pageId) || epoch !== choiceEpoch || currentId.value !== next.pageId || outcome.value !== result || pdf !== document() || fromRevision !== revision.value
      || user !== currentUser() || !canView.value || !pdf.can('view') || pdf.getRevision() !== fromRevision) return false
    index.value = position
    selectionRequest.value++
    return true
  }

  async function run(direction: 1 | -1 = 1): Promise<void> {
    clear()
    const pdf = document(), fromRevision = revision.value, userId = currentUser(), text = query.value
    if (!open.value || !canView.value || !text.length || !pdf.can('view') || replacing.value || pdf.getRevision() !== fromRevision) return
    const request = new AbortController()
    const { signal } = request
    const options = { matchCase: matchCase.value, wholeWord: wholeWord.value, signal }
    pending = request
    busy.value = true
    const owns = () => pending === request && !signal.aborted && open.value && canView.value && pdf === document()
      && revision.value === fromRevision && currentUser() === userId && pdf.can('view') && pdf.getRevision() === fromRevision
    try {
      const result = await queue.run(async () => owns() ? pdf.search(text, options) : undefined, signal, false)
      if (!result || !owns()) return
      outcome.value = result
      choose(firstPdfFindHit(result.matches, pdf.getPages(), currentId.value, direction))
    } catch (reason) {
      if (owns() && !(reason instanceof DOMException && reason.name === 'AbortError')) {
        error.value = reason instanceof Error ? reason.message : '无法查找 PDF 文字。'
      }
    } finally {
      if (pending === request) { pending = undefined; busy.value = false }
    }
  }

  function step(direction: 1 | -1): boolean {
    const pdf = document()
    if (busy.value || replacing.value || !open.value || !canView.value || !query.value.length
      || !pdf.can('view') || pdf.getRevision() !== revision.value) return false
    const total = outcome.value?.matches.length ?? 0
    if (total) return choose(index.value < 0 ? firstPdfFindHit(outcome.value!.matches, document().getPages(), currentId.value, direction)
      : (index.value + direction + total) % total)
    if (timer !== undefined || !outcome.value) { void run(direction); return true }
    return false
  }

  function schedule(): void {
    if (timer !== undefined) clearTimeout(timer)
    timer = undefined
    if (open.value && canView.value && !replacing.value && query.value.length) timer = setTimeout(() => { void run() }, 180)
  }

  function stopReplacement(): void {
    pendingReplacement?.abort()
    replacementPage = undefined
    pendingReplacement = undefined
    replacementScope.value = undefined
    replacing.value = false
  }

  function cancelReplacement(): void {
    stopReplacement()
    schedule()
  }

  function replace(scope: 'page' | 'document'): boolean {
    const pdf = document(), userId = currentUser(), pageId = currentId.value, fromRevision = revision.value
    const text = query.value, nextText = replacement.value
    if (!replacementAllowed(scope) || !open.value || !replaceOpen.value || !text.length || busy.value || replacing.value || !canEdit.value || !canView.value
      || !(scope === 'page' ? hasPageHits.value : hasDocumentHits.value) || !pdf.can('edit') || !pdf.can('view') || pdf.getRevision() !== fromRevision) return false
    clear()
    replaced.value = undefined
    replaceError.value = ''
    const encoder = new TextEncoder()
    if (encoder.encode(text).byteLength > 1024 || encoder.encode(nextText).byteLength > 65536 || /[\r\n\u0000]/u.test(nextText)) {
      replaceError.value = '替换文字超出允许的编码长度，或包含不支持的换行字符。'
      schedule()
      return false
    }
    const request = new AbortController()
    const { signal } = request
    replacementPage = scope === 'page' ? pageId : undefined
    pendingReplacement = request
    replacementScope.value = scope
    if (pendingReplacement !== request) return false
    replacing.value = true
    const owns = () => pendingReplacement === request && !signal.aborted && replacementAllowed(scope) && open.value && replaceOpen.value && canEdit.value && canView.value
      && document() === pdf && currentUser() === userId && pdf.can('edit') && pdf.can('view')
    const options = { pageIds: scope === 'page' ? [pageId] : undefined, matchCase: matchCase.value, wholeWord: wholeWord.value, signal }
    async function run(): Promise<void> {
      try {
        const count = await queue.run(() => {
          if (!owns() || pdf.getRevision() !== fromRevision) throw new Error('PDF 内容已变化，请重新执行替换。')
          return pdf.replaceText(text, nextText, options)
        }, signal, false)
        if (owns()) replaced.value = count
      } catch (reason) {
        if (owns() && !(reason instanceof DOMException && reason.name === 'AbortError')) {
          replaceError.value = reason instanceof Error ? reason.message : '无法替换 PDF 文字。'
        }
      } finally {
        if (pendingReplacement === request) {
          replacementPage = undefined
          pendingReplacement = undefined
          replacementScope.value = undefined
          replacing.value = false
          schedule()
        }
      }
    }
    void run()
    return true
  }

  watch(() => !replacementScope.value || replacementAllowed(replacementScope.value), allowed => {
    if (!allowed && pendingReplacement) cancelReplacement()
  }, { flush: 'sync' })

  watch(currentId, page => {
    if (pendingReplacement && replacementPage !== undefined && replacementPage !== page) cancelReplacement()
  }, { flush: 'sync' })

  watch([open, query, matchCase, wholeWord, revision, canView], () => {
    clear()
    schedule()
  }, { flush: 'sync' })

  watch([query, replacement, matchCase, wholeWord], () => {
    if (pendingReplacement) cancelReplacement()
    replaced.value = undefined
    replaceError.value = ''
  }, { flush: 'sync' })

  watch([open, replaceOpen, canEdit, canView], ([opened, replaceShown, editable, visible]) => {
    if (!opened || !editable || !visible) replaceOpen.value = false
    if (!opened || !replaceShown || !editable || !visible) {
      if (pendingReplacement) cancelReplacement()
      replaced.value = undefined
      replaceError.value = ''
    }
  }, { flush: 'sync' })

  watch([document, currentUser], () => {
    open.value = false
    query.value = ''
    replacement.value = ''
    stopReplacement()
    clear()
  }, { flush: 'sync' })

  onScopeDispose(() => { stopReplacement(); clear() })
  return { open, query, matchCase, wholeWord, outcome, index, selectionRequest, busy, error, rectangles, step,
    replaceOpen, replacement, replacing, replaced, replaceError, hasPageHits, hasDocumentHits, replace, cancelReplacement }
}
