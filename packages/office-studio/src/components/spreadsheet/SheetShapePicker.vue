<script setup lang="ts">
import { computed, ref } from 'vue'
import { Button, Form, FormItem, Input, Tabs, Tooltip, theme } from 'antdv-next'
import { SHEET_SHAPE_CATALOG, type SheetShapeCatalogEntry } from '../../features/sheet-shapes/sheet-shape-catalog.ts'
import SheetShapePreview from './SheetShapePreview.vue'
import SheetSmartArtPicker from './SheetSmartArtPicker.vue'
import type { SheetShapeCreateInput } from '../../features/sheet-shapes/sheet-shape-authoring.ts'
const props = defineProps<{ disabled?: boolean; excludeLines?: boolean; allowSmartArt?: boolean }>()
const emit = defineEmits<{ (event: 'insert', input: { create: SheetShapeCreateInput }): void }>()
const search = ref(''), mode = ref('shape'), { token } = theme.useToken()
const groups = computed(() => SHEET_SHAPE_CATALOG.filter(group => !props.excludeLines || group.id !== 'line').map(group => ({ ...group,
  entries: group.entries.filter(entry => !search.value || `${entry.label} ${entry.preset}`.toLowerCase().includes(search.value.toLowerCase())) })).filter(group => group.entries.length))
function select(entry: SheetShapeCatalogEntry) { if (!props.disabled) emit('insert', { create: { catalogId: entry.id } }) }
</script>
<template>
  <div class="shape-picker" :style="{ color: token.colorText, background: token.colorBgElevated, borderColor: token.colorBorderSecondary }" @pointerdown.stop>
    <Tabs v-if="allowSmartArt" v-model:active-key="mode" :items="[{key:'shape',label:'形状'},{key:'smartArt',label:'SmartArt'}]" />
    <SheetSmartArtPicker v-if="allowSmartArt&&mode==='smartArt'" :disabled="disabled" @insert="emit('insert',$event)" />
    <template v-else><Form><FormItem><Input v-model:value="search" allow-clear placeholder="搜索形状" aria-label="搜索形状" /></FormItem></Form>
    <div class="shape-picker-groups">
      <section v-for="group in groups" :key="group.id" :aria-label="group.label">
        <div class="shape-picker-label" :style="{ color: token.colorTextSecondary }">{{ group.label }}</div>
        <div class="shape-picker-grid">
          <Tooltip v-for="entry in group.entries" :key="entry.id" :title="entry.label">
            <Button type="text" :disabled="disabled" :aria-label="entry.label" class="shape-picker-button" @click="select(entry)"><SheetShapePreview :entry="entry" /></Button>
          </Tooltip>
        </div>
      </section>
    </div>
    </template>
  </div>
</template>
<style scoped>
.shape-picker { display: flex; flex-direction: column; box-sizing: border-box; width: 392px; max-width: calc(100vw - 48px); min-height: 0; padding: 8px; border: 1px solid; border-radius: 6px; }
.shape-picker > :deep(.ant-tabs), .shape-picker > :deep(.ant-form) { flex: 0 0 auto; }
.shape-picker > :deep(.smart-art-picker) { flex: 1 1 auto; }
.shape-picker-groups { flex: 1 1 auto; min-height: 0; overflow-x: hidden; overflow-y: auto; max-height: min(480px, 65vh); overscroll-behavior: contain; margin-top: 8px; }
.shape-picker-label { padding: 6px 2px; font-size: 12px; }
.shape-picker-grid { display: grid; grid-template-columns: repeat(7, minmax(0, 1fr)); gap: 2px; }
.shape-picker-button { height: 42px; padding: 0; }
.shape-picker-button canvas { display: block; width: min(42px, 100%); height: auto; aspect-ratio: 7 / 6; }
</style>
