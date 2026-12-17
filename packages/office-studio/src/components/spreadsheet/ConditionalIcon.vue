<script setup lang="ts">
import { computed } from 'vue'
import { ArrowDown, ArrowDownRight, ArrowRight, ArrowUp, ArrowUpRight, Check, Circle, Diamond, Flag, Frown, Minus, Signal, Smile, Square, Star, Triangle, TriangleAlert, X } from 'lucide-vue-next'
import { conditionalIconPreset } from '../../features/conditional-formatting/conditional-icon-presets.ts'
const props = defineProps<{ iconType: string; iconId: string; size?: number }>()
const preset = computed(() => conditionalIconPreset(props.iconType, props.iconId))
const icon = computed(() => {
  const value = preset.value
  if (!value) return undefined
  if (value.shape === 'arrow') return ({ '↑': ArrowUp, '↗': ArrowUpRight, '→': ArrowRight, '↘': ArrowDownRight, '↓': ArrowDown })[value.symbol]
  return ({ circle: Circle, triangle: Triangle, diamond: Diamond, check: Check, warning: TriangleAlert, cross: value.symbol === '−' ? Minus : X, flag: Flag, rating: Signal, progress: Circle, face: value.symbol === '☹' ? Frown : Smile, box: Square, star: Star })[value.shape]
})
</script>

<template>
  <svg v-if="preset?.tiles" :width="size ?? 18" :height="size ?? 18" viewBox="0 0 16 16" :color="preset.color" role="img" :aria-label="`${iconType} ${Number(iconId) + 1}`">
    <rect v-for="(filled, index) in preset.tiles" :key="index" :x="1 + index % 2 * 8" :y="index < 2 ? 9 : 1"
      width="6" height="6" stroke="currentColor" :fill="filled ? 'currentColor' : 'none'" />
  </svg>
  <span v-else-if="preset?.shape === 'progress'" role="img" :aria-label="`${iconType} ${Number(iconId) + 1}`"
    :style="{ color: preset.color, fontSize: (size ?? 18) + 'px', lineHeight: 1 }">{{ preset.symbol }}</span>
  <component :is="icon" v-else-if="icon" :size="size ?? 18" :color="preset?.color" :aria-label="`${iconType} ${Number(iconId) + 1}`" />
</template>
