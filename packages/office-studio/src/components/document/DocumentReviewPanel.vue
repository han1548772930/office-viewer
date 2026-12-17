<script setup lang="ts">
import { DocRevisionKind } from '../../domain/document-kinds'
import { Alert, Button, Drawer, Empty, Form, FormItem, InputPassword, Modal, Pagination, Select, Space, Tag, theme } from 'antdv-next'
import { computed, onBeforeUnmount, ref, shallowRef, watch } from 'vue'
import type { DocumentReviewPanelAction } from '../../api/document-revision-commands'
import type { FDocument } from '../../api/facade'
import type { DocumentModel } from '../../domain/model'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../../features/document/model/document-block-host'
import type { DocumentProtectionMode } from '../../features/document/model/document-review-protection'
import { sameTarget, textTargets, type DocumentSelection } from '../../features/document/model/document-model'
import type { DocumentReviewState, DocumentRevisionDecision, DocumentRevisionInfo, DocumentRevisionPreviewMode, DocumentRevisionScope } from '../../features/document/services/document-review'
import DocumentCanvasViewport from './DocumentCanvasViewport.vue'
import DocumentAutoCorrectDialog from './DocumentAutoCorrectDialog.vue'
import DocumentComparisonDialog from './DocumentComparisonDialog.vue'
import type { DocumentComparisonMode, DocumentComparisonResult } from '../../api/document-comparison-commands'

const props = defineProps<{ open: boolean; documentApi?: FDocument; modelRevision?: number; userId: string;
  readOnly?: boolean; navigationDisabled?: boolean; selection?: DocumentSelection; host?: DocumentAuxiliaryBlockHost }>()
const emit = defineEmits<{ 'update:open': [open: boolean]; navigate: [selection: DocumentSelection, host?: DocumentAuxiliaryBlockHost]; closed: []; composing: [value: boolean] }>()
const { token } = theme.useToken()
const state = shallowRef<DocumentReviewState>(), selectedId = ref<string>(), error = ref(''), page = ref(1)
const pageSize = 32
const trackingModes = [
  { value: 'local-on', label: '仅为我开启' }, { value: 'local-off', label: '仅为我关闭' },
  { value: 'global-on', label: '为所有人开启' }, { value: 'global-off', label: '为所有人关闭' },
] as const
const protectionOptions = [
  { value: 'readOnly', label: '只读', description: '可以查看和选择内容，不能编辑或评论。' },
  { value: 'comments', label: '仅评论', description: '可以添加和处理评论，不能编辑文档正文。' },
  { value: 'forms', label: '仅填写表单', description: '可以填写现有的可编辑控件，不能修改正文或控件定义。' },
  { value: 'trackedChanges', label: '仅审阅', description: '编辑将记录为修订，解除保护前不能关闭跟踪或处理修订。' },
] as const
const protectionEnforced = computed(() => state.value?.nativeProtection.enforced === true)
const reviewOnly = computed(() => state.value?.nativeProtection.reviewOnly === true)
const nativeMode = computed(() => protectionOptions.find(mode => mode.value === state.value?.nativeProtection.mode))
const selectedProtection = ref<DocumentProtectionMode>('trackedChanges')
const protectionSummary = computed(() => protectionOptions.find(mode => mode.value === selectedProtection.value)?.description)
const trackingMode = computed(() => reviewOnly.value ? 'review-only' : state.value?.localTracking == null
  ? (state.value?.globalTracking ? 'global-on' : 'global-off') : (state.value.localTracking ? 'local-on' : 'local-off'))
const autoCorrectOpen = ref(false)
const comparison = shallowRef<{ mode: DocumentComparisonMode; revision: number }>(), comparisonFeedback = shallowRef<DocumentComparisonResult>()
const protectionMode = ref<'protect' | 'unprotect'>()
const protectionPassword = ref(''), protectionConfirm = ref(''), protectionError = ref(''), protecting = ref(false)
const composing = ref(false)
function setComposing(value: boolean): void { composing.value = value; emit('composing', value) }
let protectionRequest: AbortController | undefined
const preview = shallowRef<{ model: DocumentModel; selection: DocumentSelection; mode: DocumentRevisionPreviewMode }>()
const current = computed(() => state.value?.items.find(item => item.id === selectedId.value))
const mutationsDisabled = computed(() => props.readOnly || props.navigationDisabled || composing.value)
const reviewActionsDisabled = computed(() => mutationsDisabled.value || protectionEnforced.value)
const allEditable = computed(() => {
  const summary = state.value
  return !!summary && !reviewActionsDisabled.value && summary.unresolved === 0 && !!summary.items.length && summary.items.every(item => item.editable)
})
const visibleItems = computed(() => state.value?.items.slice((page.value - 1) * pageSize, page.value * pageSize) ?? [])
let loadedRevision: number | undefined

function guarded(callback: () => void): void {
  error.value = ''
  try { callback() } catch (cause) { error.value = cause instanceof Error ? cause.message : String(cause) }
}
function refresh(): void {
  const api = props.documentApi
  if (!api || api.isDisposed) { state.value = undefined; loadedRevision = undefined; return }
  // Drop the old list before reading: a denied refresh must not leave its text visible.
  state.value = undefined; loadedRevision = undefined
  const revision = api.getModelRevision(), history = api.getHistoryGeneration(), source = api.getModel(), userId = props.userId
  const summary = api.getReviewState()
  if (!props.open || api.isDisposed || api !== props.documentApi || userId !== props.userId || userId !== api.getCurrentUserId()
    || source !== api.getModel() || history !== api.getHistoryGeneration() || api.getModelRevision() !== revision) return
  state.value = summary; loadedRevision = revision
  page.value = Math.min(page.value, Math.max(1, Math.ceil(summary.items.length / pageSize)))
  if (!summary.items.some(change => change.id === selectedId.value)) selectedId.value = undefined
}
watch(() => [props.open, props.documentApi, props.modelRevision, props.userId], () => {
  preview.value = undefined
  if (props.open) guarded(refresh)
  else { autoCorrectOpen.value = false; comparison.value = undefined; comparisonFeedback.value = undefined; closeProtection() }
}, { immediate: true })
watch(() => [props.documentApi, props.userId], () => { comparison.value = undefined; comparisonFeedback.value = undefined; closeProtection(); selectedId.value = undefined; state.value = undefined; page.value = 1; if (props.open) guarded(refresh) })

onBeforeUnmount(closeProtection)

function closeProtection(): void {
  protectionRequest?.abort(); protectionRequest = undefined
  protectionMode.value = undefined; protectionPassword.value = ''; protectionConfirm.value = ''; protectionError.value = ''; protecting.value = false
  setComposing(false)
}
function requestProtectionClose(): void { if (!composing.value && !protecting.value) closeProtection() }
function openProtection(): void {
  if (mutationsDisabled.value || !state.value) return
  closeProtection()
  selectedProtection.value = nativeMode.value?.value ?? 'trackedChanges'
  protectionMode.value = protectionEnforced.value ? 'unprotect' : 'protect'
}
async function applyProtection(): Promise<void> {
  const api = props.documentApi, mode = protectionMode.value
  if (!api || api.isDisposed || !mode || api.getModelRevision() !== loadedRevision || protecting.value || mutationsDisabled.value) return
  if (mode === 'protect' && protectionPassword.value !== protectionConfirm.value) {
    protectionError.value = '两次输入的密码不一致。'; return
  }
  const request = new AbortController(), userId = props.userId
  protectionRequest = request; protecting.value = true; protectionError.value = ''
  try {
    await api.setDocumentProtection(mode === 'protect' ? selectedProtection.value : null, protectionPassword.value, { signal: request.signal })
    if (protectionRequest !== request || api.isDisposed || api !== props.documentApi || !props.open
      || userId !== props.userId || userId !== api.getCurrentUserId()) return
    closeProtection(); guarded(refresh)
  } catch (cause) {
    if (protectionRequest === request) protectionError.value = cause instanceof Error ? cause.message : String(cause)
  } finally {
    if (protectionRequest === request) { protectionRequest = undefined; protecting.value = false }
  }
}

function select(item?: DocumentRevisionInfo, origin = false): void {
  if (!item || !props.open || props.navigationDisabled || composing.value || !props.documentApi || props.documentApi.isDisposed
    || props.documentApi.getModelRevision() !== loadedRevision) return
  const index = state.value?.items.findIndex(candidate => candidate.id === item.id) ?? -1
  if (index >= 0) page.value = Math.floor(index / pageSize) + 1
  selectedId.value = item.id; emit('navigate', origin && item.moveOrigin ? item.moveOrigin : item.selection, item.host)
}
function navigate(direction: -1 | 1): void {
  const items = state.value?.items ?? []
  if (!items.length) return
  const index = items.findIndex(item => item.id === selectedId.value)
  select(items[index < 0 ? (direction > 0 ? 0 : items.length - 1) : (index + direction + items.length) % items.length])
}
function setTrackingMode(mode: unknown): void {
  const option = trackingModes.find(entry => entry.value === mode)
  if (!option) return
  guarded(() => {
    if (reviewActionsDisabled.value || !props.documentApi || loadedRevision === undefined) return
    const enabled = option.value.endsWith('-on')
    if (option.value.startsWith('local-')) props.documentApi.setLocalRevisionTracking(enabled, loadedRevision)
    else props.documentApi.setRevisionTracking(enabled, loadedRevision)
    refresh()
  })
}
function decide(decision: DocumentRevisionDecision, scope: DocumentRevisionScope, move = false): void {
  guarded(() => {
    if (reviewActionsDisabled.value || !props.documentApi || loadedRevision === undefined || 'all' in scope && !allEditable.value) return
    const index = state.value?.items.findIndex(item => item.id === selectedId.value) ?? -1
    const result = props.documentApi.resolveRevisions(decision, scope, loadedRevision)
    refresh()
    if (move && result.resolved.length) {
      const items = state.value?.items ?? []
      select(items[Math.max(index, 0)] ?? items[0])
    }
  })
}
function sameSelection(left: DocumentSelection | undefined, right: DocumentSelection): boolean {
  return !!left && !left.tableSelection && sameTarget(left.anchor, right.anchor) && sameTarget(left.focus, right.focus)
    && left.anchor.offset === right.anchor.offset && left.focus.offset === right.focus.offset
}
function decideCurrent(decision: DocumentRevisionDecision, move = false): void {
  if (current.value?.editable) decide(decision, { id: current.value.id }, move)
}
function openPreview(mode: DocumentRevisionPreviewMode): void {
  if (!props.open || props.navigationDisabled || composing.value) return
  guarded(() => {
    const model = props.documentApi?.previewRevisions(mode), point = model && textTargets(model)[0]
    if (model && point) preview.value = { model, mode, selection: { anchor: { ...point, offset: 0 }, focus: { ...point, offset: 0 } } }
  })
}
function invoke(action: DocumentReviewPanelAction, assertCurrent?: () => void): void {
  if (!props.open || props.navigationDisabled || composing.value) return
  guarded(() => {
    assertCurrent?.()
    if (action === 'autocorrect') { autoCorrectOpen.value = true; return }
    refresh()
    assertCurrent?.()
    if (!props.open || props.navigationDisabled || action === 'open' || !state.value) return
    if (action === 'compare' || action === 'combine') {
      if (!reviewActionsDisabled.value && loadedRevision !== undefined) {
        comparisonFeedback.value = undefined; comparison.value = { mode: action, revision: loadedRevision }
      }
      return
    }
    if (action === 'toggle') { setTrackingMode(state.value.tracking ? 'local-off' : 'local-on'); return }
    if (trackingModes.some(mode => mode.value === action)) { setTrackingMode(action); return }
    if (action === 'previous' || action === 'next') { navigate(action === 'next' ? 1 : -1); return }
    if (action === 'original' || action === 'final' || action === 'markup') { openPreview(action); return }
    const decision = action.startsWith('accept') ? 'accept' : 'reject'
    if (action.endsWith('-all')) decide(decision, { all: true })
    else if (action.endsWith('-selection')) { if (props.selection) decide(decision, { selection: props.selection, host: props.host }) }
    else if (current.value && sameDocumentBlockHost(props.host, current.value.host) && sameSelection(props.selection, current.value.selection)) decideCurrent(decision, action.endsWith('-and-next'))
    else if (props.selection) decide(decision, { selection: props.selection, host: props.host }, action.endsWith('-and-next'))
  })
}
defineExpose({ invoke })
</script>

<template>
  <Drawer :open="open" title="审阅修订" :size="420" :mask="false" destroy-on-hidden
    :keyboard="!composing && !navigationDisabled" :closable="{ disabled: composing || navigationDisabled }"
    :focusable="{ focusTriggerAfterClose: false }"
    :after-open-change="visible => { if (!visible) emit('closed') }" @close="emit('update:open', false)">
    <Alert v-if="error" type="error" :message="error" show-icon />
    <Form v-if="state" layout="vertical">
      <FormItem label="跟踪更改">
        <Select :value="trackingMode" :options="reviewOnly ? [{ value: 'review-only', label: '锁定为跟踪更改' }] : [...trackingModes]"
          :disabled="reviewActionsDisabled" aria-label="跟踪更改" @change="setTrackingMode" />
      </FormItem>
      <FormItem label="编辑限制">
        <Space wrap>
          <Tag v-if="protectionEnforced">{{ nativeMode?.label ?? '原生编辑或格式限制' }}</Tag>
          <Button :disabled="mutationsDisabled" @click="openProtection">
            {{ reviewOnly ? '停止仅审阅保护' : protectionEnforced ? '解除编辑保护' : '设置编辑保护' }}
          </Button>
        </Space>
      </FormItem>
    </Form>
    <Space wrap>
      <Button :disabled="navigationDisabled || !state?.items.length" @click="navigate(-1)">上一处</Button>
      <Button :disabled="navigationDisabled || !state?.items.length" @click="navigate(1)">下一处</Button>
      <Button :disabled="navigationDisabled || !state || !!state.unresolved" @click="openPreview('original')">原始版</Button>
      <Button :disabled="navigationDisabled || !state || !!state.unresolved" @click="openPreview('final')">最终版</Button>
      <Button :disabled="navigationDisabled || !state || !!state.unresolved" @click="openPreview('markup')">完整标记</Button>
    </Space>
    <Alert v-if="state?.unresolved" class="review-section" type="warning" show-icon
      :message="`此文档还有 ${state.unresolved} 处未支持的原生修订，当前可逐项处理下方列出的正文修订。`" />
    <Space v-if="state" class="review-section" wrap>
      <Button :disabled="reviewActionsDisabled || !!state.unresolved" @click="invoke('compare')">比较文档</Button>
      <Button :disabled="reviewActionsDisabled || !!state.unresolved" @click="invoke('combine')">合并文档修订</Button>
    </Space>
    <Alert v-if="comparisonFeedback" class="review-section" type="success" show-icon
      :message="comparisonFeedback.changed ? `待处理修订：${comparisonFeedback.insertions} 处插入，${comparisonFeedback.deletions} 处删除。` : '文档没有新的差异。'" />
    <Empty v-if="state && !state.items.length" class="review-section" description="没有可查看的正文修订" />
    <div v-else-if="state" class="review-section revision-list" role="list" aria-label="修订列表">
      <div v-for="item in visibleItems" :key="item.id" role="listitem" class="revision-item"
        :style="{ borderColor: token.colorBorderSecondary }">
        <Space wrap>
          <Tag :color="item.kind === 'formatting' ? 'purple' : item.scope === 'noteMove' ? 'blue' : item.kind === DocRevisionKind.Insertion ? 'green' : 'volcano'">{{ item.kind === 'formatting' ? (item.scope === 'tableFormat' ? '表格格式' : '段落格式') : item.scope === 'noteMove' ? '移动注释' : item.scope === 'tableDeletion' ? '删除表格' : item.scope === 'tableRow' ? (item.kind === DocRevisionKind.Insertion ? '插入表格行' : '删除表格行') : item.scope === 'paragraph' ? (item.kind === DocRevisionKind.Insertion ? '插入段落' : '删除段落') : (item.kind === DocRevisionKind.Insertion ? '插入' : '删除') }}</Tag>
          <span>{{ item.author || '未署名' }}</span>
          <span v-if="item.date" :style="{ color: token.colorTextSecondary }">{{ item.date }}</span>
        </Space>
        <p class="revision-text" :aria-label="item.kind === 'formatting' ? '格式修订' : item.scope === 'noteMove' ? '移动的注释内容' : item.kind === DocRevisionKind.Insertion ? '插入内容' : '删除内容'">{{ item.text }}</p>
        <Space wrap>
          <Button size="small" :type="selectedId === item.id ? 'primary' : 'default'" :disabled="navigationDisabled" @click="select(item)">定位</Button>
          <Button v-if="item.moveOrigin" size="small" :disabled="navigationDisabled" @click="select(item, true)">原位置</Button>
          <Button size="small" :disabled="reviewActionsDisabled || !item.editable" @click="decide('accept', { id: item.id })">接受</Button>
          <Button size="small" :disabled="reviewActionsDisabled || !item.editable" @click="decide('reject', { id: item.id })">拒绝</Button>
        </Space>
      </div>
    </div>
    <Pagination v-if="state && state.items.length > pageSize" v-model:current="page" class="review-section" size="small"
      :total="state.items.length" :page-size="pageSize" :show-size-changer="false" />
    <Space v-if="state?.items.length" class="review-section" wrap>
      <Button :disabled="reviewActionsDisabled || !current?.editable" @click="decideCurrent('accept', true)">接受并到下一处</Button>
      <Button :disabled="reviewActionsDisabled || !current?.editable" @click="decideCurrent('reject', true)">拒绝并到下一处</Button>
      <Button :disabled="reviewActionsDisabled || !selection" @click="invoke('accept-selection')">接受选区</Button>
      <Button :disabled="reviewActionsDisabled || !selection" @click="invoke('reject-selection')">拒绝选区</Button>
      <Button :disabled="!allEditable" @click="decide('accept', { all: true })">接受全部</Button>
      <Button :disabled="!allEditable" @click="decide('reject', { all: true })">拒绝全部</Button>
    </Space>
  </Drawer>
  <Modal :open="!!protectionMode" :title="protectionMode === 'protect' ? '设置编辑保护' : reviewOnly ? '停止仅审阅保护' : '解除编辑保护'"
    ok-text="确认" cancel-text="取消" :confirm-loading="protecting" :keyboard="!composing"
    :mask="{ closable: !composing && !protecting }" :closable="{ disabled: composing || protecting }"
    :ok-button-props="{ disabled: mutationsDisabled }" :cancel-button-props="{ disabled: composing || protecting }"
    destroy-on-hidden @ok="applyProtection" @cancel="requestProtectionClose">
    <Alert v-if="protectionError" type="error" :message="protectionError" show-icon />
    <Form v-if="protectionMode === 'protect' || state?.nativeProtection.passwordRequired" layout="vertical">
      <FormItem v-if="protectionMode === 'protect'" label="允许的操作" :extra="protectionSummary">
        <Select v-model:value="selectedProtection" :options="[...protectionOptions]" aria-label="编辑保护模式" :disabled="protecting" />
      </FormItem>
      <FormItem :label="protectionMode === 'protect' ? '密码（可选）' : '保护密码'">
        <InputPassword v-model:value="protectionPassword" :maxlength="15" :disabled="protecting"
          :autocomplete="protectionMode === 'protect' ? 'new-password' : 'current-password'"
          @compositionstart="setComposing(true)" @compositionend="setComposing(false)" />
      </FormItem>
      <FormItem v-if="protectionMode === 'protect'" label="确认密码">
        <InputPassword v-model:value="protectionConfirm" :maxlength="15" :disabled="protecting" autocomplete="new-password"
          @compositionstart="setComposing(true)" @compositionend="setComposing(false)" />
      </FormItem>
    </Form>
  </Modal>
  <Modal :open="!!preview" :title="preview?.mode === 'original' ? '原始版预览' : preview?.mode === 'markup' ? '完整标记预览' : '最终版预览'" :width="1000" :footer="null"
    destroy-on-hidden @cancel="preview = undefined">
    <div v-if="preview" class="review-canvas">
      <DocumentCanvasViewport :model="preview.model" :selection="preview.selection" :zoom="100" :stories-enabled="true"
        :permission-context="{ documentId: preview.model.id ?? documentApi?.id ?? '', userId, readOnly: true }" />
    </div>
  </Modal>
  <DocumentComparisonDialog :mode="comparison?.mode" :document-api="documentApi" :expected-revision="comparison?.revision" :current-revision="modelRevision"
    :disabled="reviewActionsDisabled" :existing-changes="!!state?.items.length" @close="comparison = undefined"
    @completed="result => { comparisonFeedback = result; guarded(refresh) }" />
  <DocumentAutoCorrectDialog v-model:open="autoCorrectOpen" :document-api="documentApi" :read-only="mutationsDisabled" />
</template>

<style scoped>
.review-section { margin-top: 12px; }
.revision-list { display: grid; gap: 8px; }
.revision-item { border-block-end: 1px solid; padding: 6px 0 10px; }
.revision-text { white-space: pre-wrap; overflow-wrap: anywhere; max-block-size: 7rem; overflow: auto; }
.review-canvas { height: 70vh; overflow: auto; }
</style>
