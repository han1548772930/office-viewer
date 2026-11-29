<script setup lang="ts">
import type { SheetSmartArtData } from '../../domain/sheet-shapes'
import type { SheetSmartArtOperation } from '../../features/sheet-shapes/sheet-smart-art'
import SheetSmartArtPanel from '../spreadsheet/SheetSmartArtPanel.vue'
defineProps<{ open: boolean; data?: SheetSmartArtData; disabled?: boolean; error?: string; userId?: string }>()
const emit=defineEmits<{ (event:'operation',operation:SheetSmartArtOperation):void; (event:'convert'):void; (event:'close'):void; (event:'closed'):void }>()
</script>
<template><SheetSmartArtPanel :open="open" :data="data" :disabled="disabled" :error="error" :user-id="userId" @operation="emit('operation',$event)" @convert="emit('convert')" @close="emit('close')" @closed="emit('closed')" /></template>
