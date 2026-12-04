import { computed, onScopeDispose, ref, shallowRef, watch } from 'vue'
import type { FDocument } from '../../api/facade'
import type { DocumentModel } from '../../domain/model'
import { documentBlockHostId, sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../../features/document/model/document-block-host'
import type { DocumentPoint, DocumentSelection } from '../../features/document/model/document-model'
import { documentSpellingSelection, documentSpellingWordAt, type DocumentSpellingIssue, type DocumentSpellingOptions } from '../../features/document/spelling/document-spelling-model'
import { EMPTY_DOCUMENT_SPELLING_STATE, type DocumentSpellingState } from '../../features/document/spelling/document-spelling-session'

export interface DocumentSpellingWorkbenchOptions {
  documentApi: () => FDocument | undefined
  model: () => DocumentModel
  host?: () => DocumentAuxiliaryBlockHost | undefined
  active?: () => boolean
  editable?: () => boolean
  locate: (selection: DocumentSelection, host?: DocumentAuxiliaryBlockHost) => void
}

export function useDocumentSpelling(options: DocumentSpellingWorkbenchOptions) {
  const open = ref(false), state = shallowRef(EMPTY_DOCUMENT_SPELLING_STATE), error = ref('')
  const selectedId = ref(''), suggestions = shallowRef<readonly string[]>([]), suggestionsLoading = ref(false)
  const publishedModel = shallowRef<DocumentModel>(), publishedUser = ref(''), publishedHost = ref('')
  const api = () => { const value = options.documentApi(); return value && !value.isDisposed ? value : undefined }
  const active = () => options.active?.() !== false
  const host = () => options.host?.()
  const hostId = () => { const value = host(); return value ? documentBlockHostId(value) : '' }
  let unlisten: (() => void) | undefined, unbind: (() => void) | undefined, attached: FDocument | undefined, epoch = 0, candidateEpoch = 0
  let preferredPoint: DocumentPoint | undefined
  function attach(documentApi?: FDocument) {
    if (attached === documentApi) return
    unlisten?.(); unbind?.(); attached?.suspendSpelling()
    attached = documentApi
    unlisten = documentApi?.watchSpelling(value => { state.value = value })
    unbind = documentApi?.bindSpellingPanel(openAt)
  }
  const matches = computed(() => active() && publishedModel.value === options.model() && publishedUser.value === api()?.getCurrentUserId()
    && publishedHost.value === hostId() && state.value.status === 'ready' ? state.value.issues : [])
  const issue = computed(() => matches.value.find(word => word.id === selectedId.value))
  const issueAt = (point: DocumentPoint, scope = host()) => documentSpellingWordAt(matches.value, point, scope)
  function message(cause: unknown): string { return cause instanceof Error ? cause.message : '文档校对未完成。' }
  function scan(documentApi: FDocument, refresh = false, debounce = true): void {
    const pending = ++epoch, source = options.model(), languageHost = hostId(), user = documentApi.getCurrentUserId()
    publishedModel.value = undefined
    void documentApi.checkSpelling(host(), { refresh, debounce }).then(result => {
      if (pending !== epoch || documentApi !== api() || !active() || source !== options.model() || languageHost !== hostId() || user !== api()?.getCurrentUserId()) return
      state.value = result
      publishedUser.value = user; publishedHost.value = languageHost; publishedModel.value = source
    }).catch(cause => { if (pending === epoch && documentApi === api()) error.value = message(cause) })
  }
  watch(() => [api(), options.model(), hostId(), active(), api()?.getCurrentUserId(), api()?.getModelRevision()] as const,
    ([documentApi, , scope, isActive, user], previous) => {
      const changedOwner = !previous || documentApi !== previous[0] || user !== previous[4]
      if (changedOwner || !isActive || scope !== previous?.[2]) { open.value = false; preferredPoint = undefined }
      epoch++; candidateEpoch++; publishedModel.value = undefined; error.value = ''; selectedId.value = ''
      attach(isActive ? documentApi : undefined)
      if (documentApi && isActive) scan(documentApi)
      else state.value = EMPTY_DOCUMENT_SPELLING_STATE
    }, { immediate: true, flush: 'sync' })
  watch([matches, open], ([words, visible]) => {
    if (!visible || !words.length || words.some(item => item.id === selectedId.value)) return
    const preferred = preferredPoint && issueAt(preferredPoint)
    preferredPoint = undefined
    // An asynchronous scan must not steal another editor's selection when opened from the toolbar.
    select((preferred ?? words[0]!).id, !!preferred)
  }, { flush: 'post' })
  watch([issue, open], ([word, visible]) => {
    const pending = ++candidateEpoch, source = api()
    suggestions.value = []; suggestionsLoading.value = false
    if (!word || !visible || !source) return
    suggestionsLoading.value = true
    void source.spellingSuggestions(word.id, word.host).then(result => {
      if (pending === candidateEpoch && source === api() && issue.value?.id === word.id) suggestions.value = result
    }).catch(cause => { if (pending === candidateEpoch && source === api()) error.value = message(cause) })
      .finally(() => { if (pending === candidateEpoch) suggestionsLoading.value = false })
  }, { flush: 'post' })
  onScopeDispose(() => { epoch++; candidateEpoch++; attach(undefined) })

  function openAt(point?: DocumentPoint, scope = host()): boolean {
    if (!api() || !active() || !sameDocumentBlockHost(scope, host())) return false
    error.value = ''; preferredPoint = point; open.value = true
    const current = point && issueAt(point, scope)
    if (current) { select(current.id); preferredPoint = undefined }
    return true
  }
  function select(id: string, navigate = true): void {
    const word = matches.value.find(item => item.id === id)
    if (!word) return
    error.value = ''; selectedId.value = id
    if (navigate) options.locate(documentSpellingSelection(word), word.host)
  }
  function ignore(id: string, all: boolean): void {
    const word = matches.value.find(item => item.id === id), source = api()
    if (!word || !source) return
    try { error.value = ''; source.ignoreSpelling(id, all, word.host) }
    catch (cause) { error.value = message(cause) }
  }
  function replace(id: string, value: string): void {
    const word = matches.value.find(item => item.id === id), source = api()
    if (!word || !source || options.editable?.() === false) return
    try {
      error.value = ''
      const result = source.replaceSpelling(id, value, word.host)
      if (result.changed && result.selectionCurrent !== false && source === api() && !source.isDisposed
        && result.modelRevision === source.getModelRevision() && sameDocumentBlockHost(word.host, host())) options.locate(result.selection, word.host)
    } catch (cause) { error.value = message(cause) }
  }
  function configure(patch: Partial<DocumentSpellingOptions>): void {
    const source = api()
    if (!source) return
    const pending = ++epoch, model = options.model(), scope = hostId(), user = source.getCurrentUserId()
    error.value = ''; publishedModel.value = undefined; selectedId.value = ''; candidateEpoch++
    void source.configureSpelling(patch, host()).then(result => {
      if (pending !== epoch || !active() || source !== api() || model !== options.model() || scope !== hostId() || user !== api()?.getCurrentUserId()) return
      state.value = result; publishedUser.value = user; publishedHost.value = scope; publishedModel.value = model
    }).catch(cause => { if (pending === epoch && source === api()) error.value = message(cause) })
  }
  function refresh(): void { const source = api(); if (source) { error.value = ''; scan(source, true, false) } }
  const panelProps = computed(() => ({ state: state.value, issue: issue.value, suggestions: suggestions.value, error: error.value,
    suggestionsLoading: suggestionsLoading.value, canReplace: !!issue.value && options.editable?.() !== false && api()?.canReplaceSpelling(issue.value) === true }))
  const panelEvents = { select, ignore, replace, configure, refresh }
  return { open, matches, panelProps, panelEvents, openAt, issueAt }
}
