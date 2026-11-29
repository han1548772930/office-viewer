<script setup lang="ts">
import { ColorPicker } from 'antdv-next'
defineProps<{ color?: string; selectedColor?: string; disabled?: boolean }>()
const emit = defineEmits<{ (event: 'select', color: string): void }>()
</script>
<template><ColorPicker :value="selectedColor ?? color ?? '#000000'" value-format="hex" :disabled="disabled" show-text @update:value="value => { if (typeof value === 'string') emit('select', value) }" /></template>
