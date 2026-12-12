<script setup lang="ts">
import { computed } from 'vue'
import { createSheetBorderLines } from '../../rendering/spreadsheet/borders.ts'
import type { SheetBorderLineStyle } from '../../features/sheet-workbench/sheet-cell-border.ts'

const props = defineProps<{ pen: SheetBorderLineStyle; label: string; compact?: boolean }>()
const lines = computed(() => createSheetBorderLines(0, 5, 64, 5, props.pen, 'currentColor', 1, { x: 0, y: 0, width: 64, height: 10 }))
</script>

<template>
  <span class="sheet-border-line" :data-border-style="pen" :title="label">
    <svg v-if="lines.length" width="64" height="10" viewBox="0 0 64 10" aria-hidden="true" focusable="false">
      <line v-for="(line, index) in lines" :key="index" :x1="line.x1" :x2="line.x2" :y1="line.y1" :y2="line.y2"
        :stroke-width="line.width" stroke="currentColor" shape-rendering="crispEdges" />
    </svg>
    <span :class="{ 'sheet-border-line-caption': compact && lines.length }">{{ label }}</span>
  </span>
</template>

<style scoped>
.sheet-border-line { display: inline-flex; align-items: center; max-width: 100%; gap: 8px; vertical-align: middle; }
.sheet-border-line svg { flex: 0 1 64px; min-width: 0; }
.sheet-border-line-caption { position: absolute; inline-size: 1px; block-size: 1px; overflow: hidden; clip-path: inset(50%); }
</style>
