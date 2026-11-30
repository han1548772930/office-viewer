<script setup lang="ts">
import { Alert, Button, Drawer, Empty, Flex, Form, FormItem, Input, InputNumber, Listy, Modal, Popconfirm, Select, Space, Spin, Tag, theme } from 'antdv-next'
import { computed, onBeforeUnmount, reactive, ref, shallowRef, watch } from 'vue'
import type { OfficeEmbeddedView, OfficeServerPlugin } from '../office-server-plugin'
import type { OfficeEmbeddedSheetTarget, OfficeServerEmbedding } from '../office-server-embedding'
import { syncIdentity } from '../office-server-protocol'
import OfficeHistoryCanvas from '../../history/views/OfficeHistoryCanvas.vue'
import OfficeEmbeddedReference from './OfficeEmbeddedReference.vue'

const props = defineProps<{ plugin: OfficeServerPlugin; unitId: string; enabled: boolean; canEdit: boolean; canCopy: boolean; generation: number }>()
const emit = defineEmits<{ attached: [] }>()
const { token } = theme.useToken()
const rows = shallowRef<OfficeServerEmbedding[]>([])
const opened = shallowRef<OfficeEmbeddedView>()
const form = reactive<{ childId: string; mode: OfficeServerEmbedding['mode']; revision: number | null }>({ childId: '', mode: 'reference', revision: null })
const formOpen = ref(false), loading = ref(false), busy = ref(false), opening = ref('')
const error = ref(''), formError = ref('')
type EmbedSurface = 'tab' | 'drawing' | 'block'
const attachment = shallowRef<{ record: OfficeServerEmbedding; surface: EmbedSurface; choices: Array<{ value: string; label: string }> }>()
const targetForm = reactive<{ subUnitId?: string }>({})
let formId = ''
const modes = [{ value: 'reference', label: '实时引用' }, { value: 'snapshot', label: '版本快照' }]
const workbook = computed(() => props.plugin.studio.getWorkbookModel(props.unitId))
const document = computed(() => props.plugin.studio.getDocumentModel(props.unitId))
let catalogRequest: AbortController | undefined
let openRequest: AbortController | undefined
let alive = true

function message(reason: unknown): string {
  return reason instanceof Error ? reason.message : '无法处理嵌入文档。'
}
function closeChild(): void {
  openRequest?.abort()
  openRequest = undefined
  opened.value?.dispose()
  opened.value = undefined
  opening.value = ''
}
async function refresh(): Promise<void> {
  catalogRequest?.abort()
  if (!props.enabled) return
  const request = new AbortController()
  catalogRequest = request
  const { plugin, unitId } = props
  loading.value = true
  error.value = ''
  try {
    const result = await plugin.embeddingCatalog(unitId, request.signal)
    if (!alive || request.signal.aborted || catalogRequest !== request || props.plugin !== plugin || props.unitId !== unitId) return
    rows.value = result
    const active = opened.value?.embedding
    if (active && !result.some(row => row.embeddingId === active.embeddingId && row.childId === active.childId
      && row.mode === active.mode && row.childRevision === active.childRevision)) closeChild()
  } catch (reason) {
    if (alive && !request.signal.aborted) error.value = message(reason)
  } finally {
    if (catalogRequest === request) { catalogRequest = undefined; loading.value = false }
  }
}
async function view(record: OfficeServerEmbedding): Promise<void> {
  closeChild()
  const request = new AbortController()
  openRequest = request
  const { plugin, unitId } = props
  opening.value = record.embeddingId
  error.value = ''
  try {
    const child = await plugin.openEmbedding(unitId, record.embeddingId, request.signal)
    if (!alive || request.signal.aborted || openRequest !== request || props.plugin !== plugin || props.unitId !== unitId) child.dispose()
    else opened.value = child
  } catch (reason) {
    if (alive && !request.signal.aborted) error.value = message(reason)
  } finally {
    if (openRequest === request) opening.value = ''
  }
}
function add(): void {
  if (!props.canEdit || busy.value) return
  Object.assign(form, { childId: '', mode: 'reference', revision: null })
  formId = crypto.randomUUID()
  formError.value = ''
  formOpen.value = true
}
async function save(): Promise<void> {
  if (!props.canEdit || busy.value || !formOpen.value) return
  const { plugin, unitId } = props
  busy.value = true
  formError.value = ''
  try {
    const childId = syncIdentity(form.childId.trim(), '来源文档标识')
    if (childId === unitId) throw new Error('请选择与当前文档不同的来源。')
    if (form.mode === 'snapshot' && form.revision !== null && (!Number.isSafeInteger(form.revision) || form.revision < 0)) throw new Error('请输入非负的已确认版本。')
    await plugin.addEmbedding(unitId, { embeddingId: formId, childId, mode: form.mode,
      ...(form.mode === 'snapshot' && form.revision !== null ? { childRevision: form.revision } : {}) })
    if (alive && props.plugin === plugin && props.unitId === unitId) { formOpen.value = false; await refresh() }
  } catch (reason) {
    if (alive && props.plugin === plugin && props.unitId === unitId) formError.value = message(reason)
  } finally { if (alive) busy.value = false }
}
async function remove(record: OfficeServerEmbedding): Promise<void> {
  if (!props.canEdit || busy.value) return
  const { plugin, unitId } = props
  busy.value = true
  error.value = ''
  try {
    await plugin.removeEmbedding(unitId, record.embeddingId)
    if (opened.value?.embedding.embeddingId === record.embeddingId) closeChild()
    if (alive && props.plugin === plugin && props.unitId === unitId) await refresh()
  } catch (reason) {
    if (alive) error.value = message(reason)
  } finally { if (alive) busy.value = false }
}
async function attach(record: OfficeServerEmbedding, surface: EmbedSurface, confirmTarget = false): Promise<void> {
  if (!props.canEdit || busy.value || !props.enabled) return
  const { plugin, unitId, generation } = props
  const current = () => alive && props.enabled && props.plugin === plugin && props.unitId === unitId && props.generation === generation
  busy.value = true
  error.value = ''
  try {
    if (!confirmTarget) {
      const choices = await plugin.listEmbeddingSheetTargets(unitId, record.embeddingId)
      if (!current()) return
      if (choices.length) {
        targetForm.subUnitId = undefined
        attachment.value = { record, surface, choices }
        return
      }
    }
    const target: OfficeEmbeddedSheetTarget | undefined = confirmTarget && targetForm.subUnitId ? { subUnitId: targetForm.subUnitId } : undefined
    if (surface === 'tab') await plugin.attachEmbeddingSheetTab(unitId, record.embeddingId, target)
    else if (surface === 'drawing') await plugin.attachEmbeddingSheetDrawing(unitId, record.embeddingId, undefined, target)
    else await plugin.attachEmbeddingDocBlock(unitId, record.embeddingId, undefined, target)
    if (current()) { attachment.value = undefined; emit('attached') }
  }
  catch (reason) { if (current()) error.value = message(reason) }
  finally { if (alive) busy.value = false }
}
watch(() => [props.enabled, props.plugin, props.unitId] as const, ([enabled]) => {
  catalogRequest?.abort()
  closeChild()
  formOpen.value = false
  attachment.value = undefined
  rows.value = []
  if (enabled) void refresh()
}, { immediate: true })
watch(() => props.generation, () => { void refresh() })
watch(() => opened.value?.active.value, active => {
  if (active === false) {
    closeChild()
    error.value = '嵌入关系或查看权限已失效。'
  }
})
onBeforeUnmount(() => { alive = false; catalogRequest?.abort(); closeChild() })
</script>

<template>
  <Alert v-if="error" type="error" show-icon :message="error" />
  <Space wrap :style="{ marginBlockEnd: token.marginSM + 'px' }">
    <Button v-if="canEdit" size="small" :disabled="busy" @click="add">添加嵌入</Button>
    <Button size="small" :loading="loading" @click="refresh">刷新嵌入目录</Button>
  </Space>
  <Spin :spinning="loading">
    <Listy v-if="rows.length" :items="rows" row-key="embeddingId" :row-hoverable="false">
      <template #itemRender="record">
        <Flex align="center" justify="space-between" :gap="8" wrap>
          <Space wrap>
            <span>{{ record.childId }}</span>
            <Tag>{{ record.mode === 'snapshot' ? '快照版本 ' + record.childRevision : '实时引用' }}</Tag>
          </Space>
          <Space wrap>
            <Button size="small" :loading="opening === record.embeddingId" @click="view(record)">打开嵌入</Button>
            <Button v-if="workbook && canEdit" size="small" :disabled="busy" @click="attach(record, 'tab')">作为工作表标签</Button>
            <Button v-if="workbook && canEdit" size="small" :disabled="busy" @click="attach(record, 'drawing')">插入浮动对象</Button>
            <Button v-if="document && canEdit" size="small" :disabled="busy" @click="attach(record, 'block')">插入正文块</Button>
            <Popconfirm v-if="canEdit" title="移除此嵌入关系？" :disabled="busy" @confirm="remove(record)">
              <Button size="small" danger :disabled="busy">移除</Button>
            </Popconfirm>
          </Space>
        </Flex>
      </template>
    </Listy>
    <Empty v-else :image="Empty.PRESENTED_IMAGE_SIMPLE" description="当前文档没有嵌入关系" />
  </Spin>
  <Modal :open="formOpen" title="添加嵌入" :confirm-loading="busy" :ok-button-props="{ disabled: !canEdit }"
    :mask-closable="false" @ok="save" @cancel="!busy && (formOpen = false)">
    <Alert v-if="formError" type="error" show-icon :message="formError" />
    <Form :model="form" layout="vertical" :disabled="busy || !canEdit" @finish="save">
      <FormItem label="共享文档标识" name="childId" required><Input v-model:value="form.childId" :maxlength="256" /></FormItem>
      <FormItem label="嵌入方式" name="mode"><Select v-model:value="form.mode" :options="modes" /></FormItem>
      <FormItem v-if="form.mode === 'snapshot'" label="来源版本" name="revision" extra="留空时使用来源文档最新的已确认版本。">
        <InputNumber v-model:value="form.revision" :min="0" />
      </FormItem>
    </Form>
  </Modal>
  <Modal :open="!!attachment" title="嵌入工作表" :confirm-loading="busy" :ok-button-props="{ disabled: !canEdit }"
    :mask-closable="false" @ok="attachment && attach(attachment.record, attachment.surface, true)" @cancel="!busy && (attachment = undefined)">
    <Alert v-if="error" type="error" show-icon :message="error" />
    <Form :model="targetForm" layout="vertical" :disabled="busy || !canEdit"
      @finish="attachment && attach(attachment.record, attachment.surface, true)">
      <FormItem label="打开时显示" name="subUnitId">
        <Select v-model:value="targetForm.subUnitId" :options="attachment?.choices ?? []" allow-clear placeholder="使用来源工作簿默认视图" />
      </FormItem>
    </Form>
  </Modal>
  <Drawer :open="!!opened" :title="opened?.mode === 'snapshot' ? opened.model.name : opened?.embedding.childId" :size="1080"
    :destroy-on-hidden="true" @close="closeChild">
    <OfficeEmbeddedReference v-if="opened?.mode === 'reference' && opened.active.value" :key="opened.embedding.embeddingId" :view="opened" />
    <OfficeHistoryCanvas v-else-if="opened?.mode === 'snapshot' && opened.active.value" :key="opened.embedding.embeddingId" data-office-embedded-editor :model="opened.model"
      :revision="opened.revision" :user-id="plugin.studio.currentUserId" :zoom="100" :can-copy="canCopy" />
  </Drawer>
</template>
