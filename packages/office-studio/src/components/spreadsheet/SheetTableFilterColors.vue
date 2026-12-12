<script setup lang="ts">
import { Button, theme } from 'antdv-next'
import { computed } from 'vue'
import type { DataPanelColor } from '../../features/sheet-sort-filter/sheet-data-panel-state.ts'

const props = defineProps<{
  fills: DataPanelColor[]; texts: DataPanelColor[]; selectedFills: (string | null)[]; selectedTexts: string[]; disabled: boolean
}>()
const emit = defineEmits<{ toggle: [item: DataPanelColor, target: 'fill' | 'text'] }>()
const { token } = theme.useToken()
const groups = computed(() => [
  { target: 'fill' as const, title: '单元格填充颜色', items: props.fills, checked: new Set(props.selectedFills) },
  { target: 'text' as const, title: '单元格文本颜色', items: props.texts, checked: new Set<string | null>(props.selectedTexts) },
].filter(group => group.items.length > 1))
</script>

<template>
  <div class="table-filter-colors">
    <section v-for="group in groups" :key="group.target" :aria-label="group.title">
      <h3>{{ group.title }}</h3>
      <div class="table-filter-palette">
        <Button v-for="item in group.items" :key="item.key" size="small" shape="circle" class="table-filter-color"
          :disabled="disabled" :aria-label="`${group.title} ${item.label}`" :title="item.label" :aria-pressed="group.checked.has(item.value)"
          :style="{ backgroundColor: group.target === 'fill' && item.value ? item.value : token.colorBgContainer }"
          @click="emit('toggle', item, group.target)">
          <span v-if="!item.value" aria-hidden="true">⊘</span>
          <span v-else-if="group.target === 'text'" aria-hidden="true" :style="{ color: item.value }">A</span>
          <span v-if="group.checked.has(item.value)" class="table-color-check" aria-hidden="true">✓</span>
        </Button>
      </div>
    </section>
    <div v-if="!groups.length" class="table-color-empty">此列仅包含一种颜色</div>
  </div>
</template>

<style scoped>
.table-filter-colors { display: grid; gap: 16px; overflow: auto; padding: 8px; }
.table-filter-colors h3 { margin: 0 0 8px; font-size: 14px; font-weight: 400; }
.table-filter-palette { display: grid; grid-template-columns: repeat(8, 24px); gap: 8px; }
.table-filter-color { position: relative; font-size: 18px; width: 24px; min-width: 24px; height: 24px; padding: 0; border-color: v-bind('token.colorBorder'); }
.table-filter-color:enabled:is(:hover, :focus-visible) { outline: 2px solid v-bind('token.colorPrimary'); outline-offset: 2px; }
.table-color-check { position: absolute; bottom: -4px; right: -4px; width: 12px; height: 12px; border-radius: 50%; line-height: 12px; font-size: 12px; color: v-bind('token.colorSuccess'); background: v-bind('token.colorBgContainer'); }
.table-color-empty { text-align: center; color: v-bind('token.colorTextSecondary'); }
</style>
