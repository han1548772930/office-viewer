<script setup lang="ts">
import { computed, ref } from 'vue'
import { Button, Modal, Select, Spin, theme } from 'antdv-next'
import type { OfficeOleRuntime } from './office-ole-runtime'
import OfficeHistoryCanvas from '../history/views/OfficeHistoryCanvas.vue'

const props = defineProps<{ runtime: OfficeOleRuntime }>()
const emit = defineEmits<{ focus: [] }>()
const { token } = theme.useToken(), zoom = ref(100)
const preview = computed(() => props.runtime.previewState.value), loading = computed(() => props.runtime.previewLoading.value)
const open = computed({ get: () => !!preview.value || !!loading.value, set: value => { if (!value) props.runtime.closePreview() } })
const canCopy = computed(() => {
  const current = preview.value
  if (current?.kind !== 'office' || !current.canCopy) return false
  try { current.studio.assertCanCopyContent(current.model.id!); return true } catch { return false }
})
</script>

<template>
  <Modal v-model:open="open" :title="preview?.name ?? loading?.name ?? '附件预览'" :width="1200" centered :footer="null"
    :destroy-on-hidden="true" :focus-trigger-after-close="false" :after-close="() => emit('focus')" :styles="{ body: { padding: 0 } }">
    <div class="office-ole-preview" :style="{ background: token.colorBgContainer }" data-office-ole-preview>
      <div v-if="loading" class="office-ole-loading" role="status"><Spin /><span>正在读取并准备附件预览…</span><Button @click="runtime.closePreview()">取消</Button></div>
      <template v-else-if="preview?.kind === 'office'">
        <div class="office-ole-preview-controls"><Select v-model:value="zoom" aria-label="附件预览缩放" :options="[50, 75, 100, 125, 150, 200].map(value => ({ value, label: `${value}%` }))" /></div>
        <OfficeHistoryCanvas :key="preview.model.id" :model="preview.model" :studio="preview.studio" :revision="0"
          :user-id="preview.studio.currentUserId" :permission-admin-user-id="preview.studio.permissionAdminUserId" :zoom="zoom" :can-copy="canCopy" />
      </template>
      <iframe v-else-if="preview?.kind === 'pdf'" class="office-ole-native-preview" :src="preview.url" :title="preview.name" />
      <div v-else-if="preview?.kind === 'image'" class="office-ole-image-preview"><img :src="preview.url" :alt="preview.name" /></div>
    </div>
  </Modal>
</template>

<style scoped>
.office-ole-preview { height: min(72vh, 760px); min-height: 260px; display: flex; flex-direction: column; overflow: hidden; }
.office-ole-loading { margin: auto; display: flex; gap: 12px; align-items: center; }
.office-ole-preview-controls { padding: 6px 12px; flex: none; }
.office-ole-preview :deep(.history-canvas) { flex: 1; min-height: 0; }
.office-ole-native-preview { width: 100%; height: 100%; border: 0; }
.office-ole-image-preview { flex: 1; overflow: auto; display: grid; place-items: center; }
.office-ole-image-preview img { max-width: 100%; max-height: 100%; object-fit: contain; }
</style>
