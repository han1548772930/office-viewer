<script setup lang="ts">
import { computed, ref, watch } from 'vue'
import { Alert, Button, Modal } from 'antdv-next'
import { sheetCellShiftDirectionForCommand, type SheetCellShiftConfirmationRequest } from '../../features/sheet-workbench/sheet-cell-shift-command.ts'
import { formatProtectionRange } from '../../features/sheet-protection/range-protection.ts'
import { normalizeSheetCommandRange } from '../../features/sheet-workbench/sheet-range-command.ts'

const props = defineProps<{ request: SheetCellShiftConfirmationRequest | null; error: string }>()
const visibleCount = ref(8)
watch(() => props.request?.requestId, () => { visibleCount.value = 8 })
const action = computed(() => {
  const direction = props.request && sheetCellShiftDirectionForCommand(props.request.commandId)
  return direction ? { right: '插入并右移', down: '插入并下移', left: '删除并左移', up: '删除并上移' }[direction] : '移动'
})
const emit = defineEmits<{ confirm: []; cancel: []; closed: [] }>()
</script>

<template>
  <Modal :closable="{ afterClose: () => emit('closed') }" :open="Boolean(request)" title="合并单元格" ok-text="继续" cancel-text="取消" :width="440"
    :mask="{ closable: false }" :focus-trigger-after-close="false" @ok="emit('confirm')" @cancel="emit('cancel')" >
    <p>{{ action }} {{ request?.input.range ? formatProtectionRange(normalizeSheetCommandRange(request.input.range)) : '' }} 时，需要拆分以下 {{ request?.mergeRanges.length ?? 0 }} 个合并区域：</p>
    <div v-if="request" class="sheet-shift-merges" role="region" aria-label="将拆分的合并区域" tabindex="0">
      <p v-for="range in request.mergeRanges.slice(0, visibleCount)" :key="formatProtectionRange(range)">{{ formatProtectionRange(range) }}</p>
      <Button v-if="request.mergeRanges.length > visibleCount" type="link" size="small" @click="visibleCount += 8">
        查看更多（剩余 {{ request.mergeRanges.length - visibleCount }} 个）
      </Button>
    </div>
    <Alert v-if="error" type="error" :title="error" show-icon role="alert" />
  </Modal>
</template>

<style scoped>
.sheet-shift-merges { max-height: 40vh; overflow: auto; overscroll-behavior: contain; }
.sheet-shift-merges p { margin: 0 0 4px; }
</style>
