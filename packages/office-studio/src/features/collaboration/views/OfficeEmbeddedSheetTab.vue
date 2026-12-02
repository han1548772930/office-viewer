<script setup lang="ts">
import { Alert, Button, Result, Spin } from 'antdv-next'
import { computed, defineAsyncComponent, onBeforeUnmount, ref, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../../api/office-studio'
import type { OfficeEmbeddedSheetTab } from '../office-server-embedding'
import { officeServerPluginForUnit, type OfficeEmbeddedView } from '../office-server-plugin'
import { useOfficeServerStore } from '../office-server-store'
import type { OfficeHistoryLocation } from '../../history/office-history-diff'
import { historyDefaultWorksheetId } from '../../history/office-history-access'
import { canCopyStoredOfficeEmbedding, canViewStoredOfficeEmbedding, openStoredOfficeEmbedding } from '../office-embedded-snapshot'
import { openLocalOfficeEmbedding } from '../../embedding/office-embed-view'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'
import { cloneModel } from '../../../domain/serialization'

const OfficeEmbeddedReference = defineAsyncComponent(() => import('./OfficeEmbeddedReference.vue'))
const OfficeHistoryCanvas = defineAsyncComponent(() => import('../../history/views/OfficeHistoryCanvas.vue'))
const props = defineProps<{ studio: OfficeStudio; unitId: string; tab: OfficeEmbeddedSheetTab; active: boolean }>()
const view = shallowRef<OfficeEmbeddedView>()
const loading = ref(false), error = ref('')
defineExpose({ view, loading, error, retry: open })
const store = computed(() => useOfficeServerStore(props.studio.pinia))
const policy = computed(() => store.value.policies[props.unitId])
const canConnect = computed(() => props.active && policy.value?.capabilities.view === true
  && store.value.blockedViews[props.unitId] !== true
  && ![401, 403].includes(store.value.connections[props.unitId]?.error?.status ?? 0))
const changes = computed(() => store.value.embeddingChanges[props.unitId])
const canViewSnapshot = computed(() => props.active && !!props.tab.snapshot
  && canViewStoredOfficeEmbedding(props.studio, props.unitId) && store.value.blockedViews[props.unitId] !== true
  && (policy.value === undefined || policy.value.capabilities.view === true))
const canViewLocal = computed(() => props.active && !!props.tab.source
  && canViewStoredOfficeEmbedding(props.studio, props.unitId) && store.value.blockedViews[props.unitId] !== true
  && (policy.value === undefined || policy.value.capabilities.view === true))
const useLocalSource = computed(() => !!props.tab.source && (!props.tab.snapshot || props.tab.interaction === 'interactive'
  && typeof props.tab.source.ref !== 'string' && props.tab.source.ref.file.kind === 'self'))
let cachedAnchor: OfficeEmbeddedSheetTab | undefined
const loadAnchor = computed(() => {
  // Geometry publications rebuild decoded wrappers. Reuse an equivalent
  // locator/snapshot so layout does not close the live child and its inputs.
  if (cachedAnchor && equivalentModelData(cachedAnchor, props.tab, ['displayTarget', 'interaction', 'sourceMeta'])) return cachedAnchor
  cachedAnchor = cloneModel(props.tab)
  return cachedAnchor
})
const snapshotLocation = computed<OfficeHistoryLocation | undefined>(() => {
  const snapshot = view.value
  if (snapshot?.mode !== 'snapshot' || snapshot.model.kind !== 'workbook') return
  const id = historyDefaultWorksheetId(snapshot.model, props.studio.currentUserId, props.tab.displayTarget?.subUnitId)
  const worksheet = snapshot.model.sheets.find(sheet => sheet.id === id)
  if (!worksheet) return
  return { kind: 'sheet', sheetId: id, label: worksheet.name, range: { startRow: 0, endRow: 0, startCol: 0, endCol: 0 } }
})
let request: AbortController | undefined
function close(): void {
  request?.abort()
  request = undefined
  view.value?.dispose()
  view.value = undefined
  loading.value = false
}
async function open(): Promise<void> {
  close()
  error.value = ''
  if (!props.active) return
  const plugin = officeServerPluginForUnit(props.studio, props.unitId)
  if (useLocalSource.value ? !canViewLocal.value : props.tab.snapshot ? !canViewSnapshot.value : props.tab.source ? !canViewLocal.value : !plugin || !canConnect.value) {
    error.value = props.tab.snapshot ? '当前无法查看嵌入快照。' : '请连接宿主文档以加载嵌入文档。'
    return
  }
  const owner = new AbortController()
  request = owner
  const { unitId, tab } = props
  loading.value = true
  try {
    const result = useLocalSource.value ? await openLocalOfficeEmbedding(props.studio, unitId, tab, owner.signal)
      : tab.snapshot ? await openStoredOfficeEmbedding(props.studio, unitId, tab, owner.signal)
      : tab.source ? await openLocalOfficeEmbedding(props.studio, unitId, tab, owner.signal)
      : await plugin!.openEmbedding(unitId, tab.embeddingId, owner.signal, tab.parentUnitId ?? unitId, tab.displayTarget)
    if (request !== owner || owner.signal.aborted) { result.dispose(); return }
    if (!tab.source && result.embedding.childId !== tab.childId) { result.dispose(); throw new Error('嵌入来源已变更。') }
    view.value = result
  } catch (reason) {
    if (request === owner && !owner.signal.aborted) error.value = reason instanceof Error ? reason.message : '嵌入打开失败。'
  } finally { if (request === owner) loading.value = false }
}
watch([
  () => props.studio, () => props.active, () => props.unitId, () => props.tab.embeddingId, () => props.tab.childId,
  () => props.tab.parentUnitId,
  loadAnchor, canViewSnapshot, canViewLocal, canConnect, () => changes.value?.reset, () => changes.value?.revisions.get(props.tab.embeddingId),
], () => { void open() }, { immediate: true })
watch(() => props.tab.displayTarget?.subUnitId, preferred => {
  const current = view.value
  if (current?.mode !== 'reference' || !current.active.value) return
  const model = current.studio.getWorkbookModel(current.embedding.childId)
  if (!model) return
  const sheetId = historyDefaultWorksheetId(model, current.studio.currentUserId, preferred)
  if (sheetId) current.studio.setSelection(model.id!, sheetId, { startRow: 0, endRow: 0, startColumn: 0, endColumn: 0 })
})
watch(() => view.value?.active.value, active => {
  if (active === false) {
    close()
    error.value = '嵌入关系或查看权限已失效。'
  }
})
onBeforeUnmount(close)
</script>

<template>
  <section class="office-embedded-tab" data-office-embedded-editor aria-label="嵌入文档">
    <OfficeEmbeddedReference v-if="view?.mode === 'reference' && view.active.value" :key="view.embedding.embeddingId" :view="view" />
    <OfficeHistoryCanvas v-else-if="view?.mode === 'snapshot' && view.active.value" :key="view.embedding.embeddingId" :model="view.model"
      :revision="view.revision" :user-id="studio.currentUserId" :zoom="100" :location="snapshotLocation"
      :can-copy="canCopyStoredOfficeEmbedding(studio, unitId) && (!policy || policy.capabilities.copy === true)" />
    <Result v-else-if="loading" title="正在打开嵌入文档"><template #icon><Spin /></template></Result>
    <Alert v-else-if="error" type="warning" show-icon :message="error">
      <template v-if="canConnect || canViewLocal" #action><Button size="small" @click="open">重试</Button></template>
    </Alert>
  </section>
</template>

<style scoped>
.office-embedded-tab { flex: 1; min-width: 0; min-height: 0; overflow: hidden; }
</style>
