<script setup lang="ts">
import { computed, shallowRef, watch } from 'vue'
import { Button } from 'antdv-next'
import { PDF_WORKBENCH_ACTIONS as actions } from '../../features/pdf/pdf-workbench-actions.ts'
import PdfRibbonColorPicker from './PdfRibbonColorPicker.vue'

const props = defineProps<{ unitId: string; value: string; owner: unknown; getOwner: () => unknown; open?: boolean; disabled?: boolean;
  clearDisabled?: boolean; exitDisabled?: boolean }>()
const emit = defineEmits<{ insert: [params: { value: string }]; execute: [commandId: string, params: { unitId: string }]; 'update:open': [value: boolean] }>()
const owner = shallowRef<unknown>()
watch(() => props.open, open => { owner.value = open ? props.owner : undefined }, { immediate: true, flush: 'sync' })
const unavailable = computed(() => !props.open || props.disabled || owner.value !== props.owner || owner.value !== props.getOwner())
watch(() => props.owner, value => { if (props.open && value !== owner.value) emit('update:open', false) }, { flush: 'sync' })

function apply(value: { value: string }): void { if (!unavailable.value) emit('insert', value) }
function run(commandId: string): void {
  if (unavailable.value || commandId === actions.clearInk && props.clearDisabled || commandId === actions.selectObject && props.exitDisabled) return
  emit('execute', commandId, { unitId: props.unitId })
}
</script>

<template>
  <div class="pdf-ink-options">
    <PdfRibbonColorPicker label="画笔颜色" :value="value" :owner="owner" :get-owner="getOwner" :open="open" :disabled="unavailable" @insert="apply" />
    <Button size="small" block :disabled="unavailable || clearDisabled" @click="run(actions.clearInk)">清除本页新增墨迹</Button>
    <Button size="small" block :disabled="unavailable || exitDisabled" @click="run(actions.selectObject)">退出画笔</Button>
  </div>
</template>

<style scoped>
.pdf-ink-options { display: grid; width: 220px; gap: 8px; }
</style>
