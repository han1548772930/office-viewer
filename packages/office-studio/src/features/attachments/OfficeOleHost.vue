<script setup lang="ts">
import { computed, onBeforeUnmount, watch } from 'vue'
import { Alert, Button, Space, Spin } from 'antdv-next'
import type { OfficeStudio } from '../../api/office-studio'
import type { OfficeOleTarget } from './office-ole-carriers'
import { officeOleFor, type OfficeOleTask } from './office-ole-runtime'
import OfficeOleToolbar from './OfficeOleToolbar.vue'
import OfficeOlePreviewDialog from './OfficeOlePreviewDialog.vue'

const props = defineProps<{ studio: OfficeStudio; unitId: string; active: boolean; disabled?: boolean;
  target?: OfficeOleTarget; position?: { x: number; y: number }; viewport: { width: number; height: number } }>()
const emit = defineEmits<{ focus: []; notify: [message: string] }>()
const runtime = computed(() => officeOleFor(props.studio))
const tasks = computed(() => runtime.value.tasks.value.filter(task => task.unitId === props.unitId))
const stages = { reading: '正在读取原文件', uploading: '正在上传原文件', converting: '正在转换文档', creating: '正在创建在线文档', saving: '正在保存附件引用' }
async function retry(task: OfficeOleTask): Promise<void> {
  try { await runtime.value.convert(task) } catch (error) {
    if (!(error instanceof DOMException && error.name === 'AbortError')) emit('notify', error instanceof Error ? error.message : '转换重试失败。')
  }
}
function open(task: OfficeOleTask): void {
  try { runtime.value.open(task) } catch (error) { emit('notify', error instanceof Error ? error.message : '在线文档打开失败。') }
}
watch(() => [props.studio, props.unitId, props.active] as const, (current, previous) => {
  if (previous && (previous[0] !== current[0] || previous[1] !== current[1] || !current[2])) officeOleFor(previous[0]).deactivate(previous[1])
}, { flush: 'sync' })
onBeforeUnmount(() => runtime.value.deactivate(props.unitId))
</script>

<template>
  <div class="office-ole-host" data-office-ole-boundary>
    <OfficeOleToolbar v-if="active && target && position" :key="`${target.unitId}:${target.carrierId}`" :studio="studio" :target="target"
      :position="position" :viewport="viewport" :disabled="disabled" @focus="emit('focus')" @notify="message => emit('notify', message)" />
    <div v-if="active && tasks.length" class="office-ole-notifications" aria-live="polite" @pointerdown.stop @keydown.stop>
      <Alert v-for="task in tasks" :key="task.carrierId" :title="task.status === 'complete' ? `${task.name} 已转换为在线文档` : task.name"
        :type="task.status === 'failed' ? 'error' : task.status === 'complete' ? 'success' : 'info'" show-icon
        :closable="task.status !== 'running'" @close="runtime.dismissTask(task)">
        <template #description>
          <Space v-if="task.status === 'running'"><Spin size="small" /><span role="progressbar" :aria-valuetext="stages[task.stage]">{{ stages[task.stage] }}</span><Button size="small" @click="runtime.cancel(task)">取消</Button></Space>
          <Space v-else-if="task.status === 'failed'"><span>{{ task.error }}</span><Button size="small" :disabled="!runtime.capabilities(task).convert" @click="retry(task)">重试</Button></Space>
          <Button v-else-if="runtime.capabilities(task).open" type="link" @click="open(task)">打开在线文档</Button>
        </template>
      </Alert>
    </div>
    <OfficeOlePreviewDialog v-if="active" :key="unitId" :runtime="runtime" :studio="studio" :unit-id="unitId"
      @focus="active && !studio.isDisposed && emit('focus')" />
  </div>
</template>

<style scoped>
.office-ole-host { position: absolute; inset: 0; pointer-events: none; z-index: 7; }
.office-ole-notifications { position: absolute; right: 12px; bottom: 12px; width: min(420px, calc(100% - 24px)); max-height: 60%; overflow: auto; pointer-events: auto; display: grid; gap: 8px; }
</style>
