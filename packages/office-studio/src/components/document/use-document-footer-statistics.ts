import { ref, shallowRef, watch } from 'vue'
import type { DocumentModel } from '../../domain/model'
import type { DocumentSelection } from '../../features/document/model/document-model'
import type { DocumentPermissionContext } from '../../features/document/permissions/document-permissions'
import { calculateDocumentTextStatistics, documentStatisticsFragments, type DocumentTextStatistics } from '../../features/document/services/document-statistics'

interface StatisticsSource {
  model: DocumentModel
  locale: string
  selection?: DocumentSelection
  permission?: DocumentPermissionContext
}

/** Keep statistics tied to the model and selection that initiated the scan. */
export function useDocumentFooterStatistics(source: () => StatisticsSource | undefined) {
  const statistics = shallowRef<DocumentTextStatistics>()
  const pending = ref(false)
  watch(source, (request, _, invalidate) => {
    statistics.value = undefined
    pending.value = !!request
    if (!request) return
    const controller = new AbortController()
    const timer = globalThis.setTimeout(() => {
      const fragments = documentStatisticsFragments(request.model, request.selection, request.permission)
      void calculateDocumentTextStatistics(fragments, request.locale, controller.signal).then(result => {
        if (!controller.signal.aborted) statistics.value = result
      }).catch(() => {
        if (!controller.signal.aborted) statistics.value = undefined
      }).finally(() => {
        if (!controller.signal.aborted) pending.value = false
      })
    }, 200)
    invalidate(() => { globalThis.clearTimeout(timer); controller.abort() })
  }, { immediate: true, flush: 'sync' })
  return { statistics, pending }
}
