<script setup lang="ts">
import SheetSingleRangeDialog from './SheetSingleRangeDialog.vue'
import type { SheetPivotTableSourcePickRequest } from './use-sheet-pivot-table-source-pick.ts'

defineProps<{ request: SheetPivotTableSourcePickRequest; reference: string; locale: string; error: string }>()
const emit = defineEmits<{ change: [id: number, reference: string]; confirm: [id: number]; cancel: [id: number]; composition: [id: number, value: boolean] }>()
</script>

<template>
  <SheetSingleRangeDialog :locale="locale" :draft="reference" :disabled="!request.current()" :error="error"
    @change="text => emit('change', request.id, text)" @composition="value => emit('composition', request.id, value)"
    @confirm="emit('confirm', request.id)" @cancel="emit('cancel', request.id)" />
</template>
