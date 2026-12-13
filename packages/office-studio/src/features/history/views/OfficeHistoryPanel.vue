<script setup lang="ts">
import { computed, onBeforeUnmount, ref, shallowRef, watch } from 'vue'
import { Alert, Button, Empty, Form, FormItem, Listy, Modal, Pagination, Spin } from 'antdv-next'
import type { OfficeStudio } from '../../../api/office-studio.ts'
import type { OfficeServerPlugin } from '../../collaboration/office-server-plugin.ts'
import { officeServerPluginForUnit } from '../../collaboration/office-server-plugin.ts'
import type { SyncVersion } from '../../collaboration/office-server-protocol.ts'
import type { SyncUnitSession } from '../../collaboration/sync-unit-session.ts'
import OfficeHistoryViewer from './OfficeHistoryViewer.vue'

const props = defineProps<{ studio: OfficeStudio; unitId: string; plugin: OfficeServerPlugin; session: SyncUnitSession }>()
const user = props.studio.currentUserId, studio = props.studio, unitId = props.unitId, plugin = props.plugin, session = props.session
const page = ref(1), busy = ref(false), error = ref(''), preview = ref<number>(), restoreTarget = ref<number>()
const restoring = ref(false), alive = shallowRef(true)
const policy = computed(() => plugin.state.policies[unitId])
const versions = computed(() => plugin.state.versions[unitId] ?? [])
const visible = computed(() => versions.value.slice((page.value - 1) * 10, page.value * 10))
const timestamp = computed(() => new Intl.DateTimeFormat(studio.regionalSettings.locale.value, { dateStyle: 'medium', timeStyle: 'short' }))
function current(): boolean {
  return alive.value && props.studio === studio && props.unitId === unitId && props.plugin === plugin && props.session === session
    && !studio.isDisposed && studio.currentUserId === user && officeServerPluginForUnit(studio, unitId) === plugin
    && plugin.session(unitId) === session && policy.value?.capabilities.view === true
}
async function refresh(): Promise<void> {
  if (!current() || busy.value) return
  busy.value = true; error.value = ''
  try { await plugin.refresh(unitId) }
  catch (reason) { if (current()) error.value = reason instanceof Error ? reason.message : String(reason) }
  finally { if (alive.value) busy.value = false }
}
async function loadMore(): Promise<void> { if (current()) await plugin.loadMoreHistory(unitId) }
function open(revision: number): void { if (current() && versions.value.some(version => version.revision === revision)) preview.value = revision }
function requestRestore(revision: number): void {
  if (current() && policy.value?.capabilities.restore && revision !== session.state.serverRevision && !restoring.value) restoreTarget.value = revision
}
async function restore(): Promise<void> {
  const revision = restoreTarget.value
  if (revision === undefined || !current() || !policy.value?.capabilities.restore || restoring.value) return
  restoring.value = true; error.value = ''
  try {
    await plugin.restore(unitId, revision)
    if (current() && restoreTarget.value === revision) { restoreTarget.value = undefined; preview.value = undefined; await refresh() }
  } catch (reason) { if (current()) error.value = reason instanceof Error ? reason.message : String(reason) }
  finally { if (alive.value) restoring.value = false }
}
watch(() => [props.studio, props.unitId, props.plugin, props.session, studio.currentUserId, policy.value, plugin.state.connections[unitId]] as const,
  () => { if (!current()) { preview.value = undefined; restoreTarget.value = undefined } }, { flush: 'sync' })
watch(() => versions.value.length, count => { page.value = Math.min(page.value, Math.max(1, Math.ceil(count / 10))) })
onBeforeUnmount(() => { alive.value = false })
void refresh()
</script>

<template>
  <section aria-label="持久编辑历史">
    <Alert v-if="error" type="error" :title="error" show-icon />
    <Form layout="inline"><FormItem><Button size="small" :loading="busy" :disabled="!current()" @click="refresh">刷新版本</Button></FormItem></Form>
    <Spin v-if="busy && !versions.length" />
    <Empty v-else-if="!versions.length" description="没有历史版本" />
    <Listy v-else :items="visible" row-key="revision">
      <template #itemRender="item: SyncVersion">
        <Button type="text" block :disabled="!current()" @click="open(item.revision)">版本 {{ item.revision }} · {{ timestamp.format(item.timestamp) }}</Button>
        <p>{{ item.userId }} <span v-if="item.label">· {{ item.label }}</span></p>
      </template>
    </Listy>
    <Pagination v-if="versions.length > 10" v-model:current="page" :total="versions.length" :page-size="10" :show-size-changer="false" size="small" />
    <Button v-if="plugin.state.historyHasMore[unitId]" block :loading="plugin.state.historyLoading[unitId]" :disabled="!current()" @click="loadMore">加载更多版本</Button>
    <OfficeHistoryViewer v-if="preview !== undefined && current()" :open="true" :studio="studio" :client="plugin.client" :unit-id="unitId"
      :source-revision="preview" :versions="versions" :user-id="user" :owner="session" :current="current" :can-copy="policy?.capabilities.copy === true"
      :permission-admin-user-id="studio.permissionAdminUserId" :can-restore="policy?.capabilities.restore === true" :current-revision="session.state.serverRevision"
      :locale="studio.regionalSettings.locale.value" :history-has-more="plugin.state.historyHasMore[unitId]" :history-loading="plugin.state.historyLoading[unitId]"
      :load-more-history="loadMore" @update:open="value => { if (!value) preview = undefined }" @restore="requestRestore" />
    <Modal :open="restoreTarget !== undefined" title="恢复历史版本" :confirm-loading="restoring" :ok-button-props="{ disabled: !current() || !policy?.capabilities.restore }"
      @ok="restore" @cancel="() => { if (!restoring) restoreTarget = undefined }">
      恢复为版本 {{ restoreTarget }} 并生成新的确认版本。
    </Modal>
  </section>
</template>
