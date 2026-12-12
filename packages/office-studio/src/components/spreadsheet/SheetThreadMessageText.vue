<script setup lang="ts">
import { computed } from 'vue'
import { theme } from 'antdv-next'
import type { SheetCellThreadMessage } from '../../domain/sheet-cell-threads.ts'
import { sheetThreadMentionParts } from '../../features/sheet-workbench/sheet-thread-mention-insert.ts'

const props = defineProps<{ message: SheetCellThreadMessage }>()
const { token } = theme.useToken()
const parts = computed(() => sheetThreadMentionParts(props.message.text, props.message.mentions))
</script>

<template>
  <template v-for="(part, index) in parts" :key="index"><span v-if="part.mention" class="thread-mention" :style="{ color: token.colorPrimary }">{{ part.text }}</span><template v-else>{{ part.text }}</template></template>
</template>
