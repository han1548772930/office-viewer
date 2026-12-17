import { DocHostKind } from '../../domain/document-kinds'
import { computed, onScopeDispose, ref, shallowRef, watch } from 'vue'
import type { FDocument } from '../../api/facade'
import type { DocumentModel } from '../../domain/model'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../../features/document/model/document-block-host'
import type { DocumentPoint, DocumentSelection } from '../../features/document/model/document-model'
import { resolveDocumentBlockHost } from '../../features/document/services/document-block-host'
import { documentSpellingSelection, documentSpellingWordAt, type DocumentSpellingIssue, type DocumentSpellingOptions } from '../../features/document/spelling/document-spelling-model'
import { MAX_DOCUMENT_SPELLING_DICTIONARY_IMPORT_BYTES, decodeDocumentSpellingDictionaryFile, type DocumentSpellingPersonalEntry } from '../../features/document/spelling/document-spelling-personal-dictionary'
import { EMPTY_DOCUMENT_SPELLING_STATE } from '../../features/document/spelling/document-spelling-session'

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
  const dictionaryBusy = ref(false), dictionaryNotice = ref('')
  let dictionaryEpoch = 0
  const publishedModel = shallowRef<DocumentModel>(), publishedUser = ref('')
  const api = () => { const value = options.documentApi(); return value && !value.isDisposed ? value : undefined }
  const active = () => options.active?.() !== false
  const host = () => options.host?.()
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
    && state.value.scope === 'all' && state.value.status === 'ready' ? state.value.issues : [])
  const issue = computed(() => matches.value.find(word => word.id === selectedId.value))
  function issueAt(point: DocumentPoint, scope = host()): DocumentSpellingIssue | undefined {
    // The panel scans each linked story's authored owner once; context hits on a linked page still find that word.
    try { return documentSpellingWordAt(matches.value, point, scope?.kind === DocHostKind.Story ? resolveDocumentBlockHost(options.model(), scope).sourceHost : scope) }
    catch { return undefined }
  }
  function message(cause: unknown): string { return cause instanceof Error ? cause.message : '文档校对未完成。' }
  function scan(documentApi: FDocument, refresh = false, debounce = true): void {
    const pending = ++epoch, source = options.model(), user = documentApi.getCurrentUserId()
    publishedModel.value = undefined
    void documentApi.checkSpelling(undefined, { scope: 'all', refresh, debounce }).then(() => {
      if (pending !== epoch || documentApi !== api() || !active() || source !== options.model() || user !== api()?.getCurrentUserId()) return
      // The subscription owns state; an earlier scan can settle after a personal dictionary refresh.
      publishedUser.value = user; publishedModel.value = source
    }).catch(cause => { if (pending === epoch && documentApi === api()) error.value = message(cause) })
  }
  watch(() => [api(), options.model(), active(), api()?.getCurrentUserId(), api()?.getModelRevision()] as const,
    ([documentApi, , isActive, user], previous) => {
      const changedOwner = !previous || documentApi !== previous[0] || user !== previous[3]
      if (changedOwner || !isActive) { open.value = false; preferredPoint = undefined; resetDictionaryAction() }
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
  function resetDictionaryAction(): void { dictionaryEpoch++; dictionaryBusy.value = false; dictionaryNotice.value = '' }
  watch(open, visible => { if (!visible) resetDictionaryAction() }, { flush: 'sync' })
  onScopeDispose(() => { epoch++; candidateEpoch++; resetDictionaryAction(); attach(undefined) })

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
    if (navigate) {
      try { options.locate(documentSpellingSelection(word), word.host) }
      catch (cause) { error.value = message(cause) }
    }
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
      if (result && result.changed && result.selectionCurrent !== false && source === api() && !source.isDisposed
        && result.modelRevision === source.getModelRevision() && sameDocumentBlockHost(word.host, host())) options.locate(result.selection, word.host)
    } catch (cause) { error.value = message(cause) }
  }
  function configure(patch: Partial<DocumentSpellingOptions>): void {
    const source = api()
    if (!source) return
    const pending = ++epoch, model = options.model(), user = source.getCurrentUserId()
    error.value = ''; publishedModel.value = undefined; selectedId.value = ''; candidateEpoch++
    void source.configureSpelling(patch, undefined, 'all').then(() => {
      if (pending !== epoch || !active() || source !== api() || model !== options.model() || user !== api()?.getCurrentUserId()) return
      publishedUser.value = user; publishedModel.value = model
    }).catch(cause => { if (pending === epoch && source === api()) error.value = message(cause) })
  }
  function refresh(): void { const source = api(); if (source) { error.value = ''; scan(source, true, false) } }
  const panelProps = computed(() => ({ state: state.value, issue: issue.value, suggestions: suggestions.value, error: error.value,
    dictionaryBusy: dictionaryBusy.value, dictionaryNotice: dictionaryNotice.value, suggestionsLoading: suggestionsLoading.value, canReplace: !!issue.value && options.editable?.() !== false && api()?.canReplaceSpelling(issue.value) === true }))
  function setLanguage(id: string, language: string): void {
    const word = matches.value.find(item => item.id === id), source = api()
    if (!word || !source || options.editable?.() === false || !source.canReplaceSpelling(word)) return
    try {
      error.value = ''
      source.setProofingLanguage(documentSpellingSelection(word), { language }, word.host)
    } catch (cause) { error.value = message(cause) }
  }
  function changeDictionary(action: (source: FDocument) => boolean, success: string, unchanged: string): void {
    const source = api()
    if (!source || !active() || dictionaryBusy.value) return
    error.value = ''; dictionaryNotice.value = ''
    try { dictionaryNotice.value = action(source) ? success : unchanged }
    catch (cause) { error.value = message(cause) }
  }
  function addIssueToDictionary(id: string): void {
    const word = matches.value.find(item => item.id === id)
    if (word) changeDictionary(source => source.addSpellingIssueToDictionary(id, word.host), '已保存到个人词典。', '词条已在个人词典中。')
  }
  function addDictionaryWord(entry: DocumentSpellingPersonalEntry): void {
    changeDictionary(source => source.addSpellingDictionaryWord(entry), '已保存到个人词典。', '词条已在个人词典中。')
  }
  function removeDictionaryWord(entry: DocumentSpellingPersonalEntry): void {
    changeDictionary(source => source.removeSpellingDictionaryWord(entry), '已删除个人词条。', '词条已不在个人词典中。')
  }
  async function importDictionary(file: File, language: string): Promise<void> {
    const source = api()
    if (!source || !active() || !open.value || dictionaryBusy.value) return
    const pending = ++dictionaryEpoch, user = source.getCurrentUserId()
    const current = () => pending === dictionaryEpoch && active() && open.value && source === api() && user === source.getCurrentUserId()
    dictionaryBusy.value = true; error.value = ''; dictionaryNotice.value = ''
    try {
      if (file.size > MAX_DOCUMENT_SPELLING_DICTIONARY_IMPORT_BYTES) throw new RangeError('导入文件超过 256 KiB。')
      const text = decodeDocumentSpellingDictionaryFile(await file.arrayBuffer())
      if (!current()) return
      const count = source.importSpellingDictionary(text, language)
      dictionaryNotice.value = count ? `已导入 ${count} 个新词。` : '没有新的词条。'
    } catch (cause) { if (current()) error.value = message(cause) }
    finally { if (pending === dictionaryEpoch) dictionaryBusy.value = false }
  }
  const panelEvents = { select, ignore, replace, configure, refresh, setLanguage, addIssueToDictionary, addDictionaryWord, removeDictionaryWord, importDictionary }
  return { open, matches, panelProps, panelEvents, openAt, issueAt }
}
