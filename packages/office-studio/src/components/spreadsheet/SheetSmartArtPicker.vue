<script setup lang="ts">
import { computed, ref } from 'vue'
import { Button, Form, FormItem, Input, Select, theme } from 'antdv-next'
import { SHEET_SMART_ART_CATALOG, SHEET_SMART_ART_CATEGORIES, SHEET_SMART_ART_GALLERY, createSheetSmartArtFromLayout } from '../../features/sheet-shapes/sheet-smart-art-catalog.ts'
import type { SheetShapeCreateInput } from '../../features/sheet-shapes/sheet-shape-authoring.ts'
const props = defineProps<{ disabled?: boolean }>()
const emit = defineEmits<{ (event: 'insert', input: { create: SheetShapeCreateInput }): void }>()
const search = ref(''), category = ref('all'), { token } = theme.useToken(), catalog = new Map(SHEET_SMART_ART_CATALOG.map(row => [row.id, row])),
  groups = computed(() => SHEET_SMART_ART_CATEGORIES.filter(row => category.value === 'all' || row.id === category.value).map(row => ({ ...row, entries: SHEET_SMART_ART_GALLERY.filter(item => item.category === row.id).map(item => ({ ...item, name: catalog.get(item.id)!.name })).filter(item => !search.value || `${item.name} ${item.id}`.toLowerCase().includes(search.value.toLowerCase())) })).filter(row => row.entries.length))
function insert(id: string) { if (!props.disabled) { const smartArt = createSheetSmartArtFromLayout(id), scale = Math.min(640 / smartArt.viewport.width, 384 / smartArt.viewport.height); emit('insert', { create: { preset: 'smartArt', name: catalog.get(id)!.name, width: smartArt.viewport.width * scale, height: smartArt.viewport.height * scale, shapeData: { version: 1, smartArt } } }) } }
</script>
<template>
  <div class="smart-art-picker" :style="{ color: token.colorText, background: token.colorBgElevated }" @pointerdown.stop>
    <Form layout="vertical" :disabled="disabled">
      <FormItem><Input v-model:value="search" allow-clear placeholder="搜索 SmartArt 布局" aria-label="搜索 SmartArt 布局" /></FormItem>
      <FormItem><Select v-model:value="category" :options="[{value:'all',label:'全部'},...SHEET_SMART_ART_CATEGORIES.map(row=>({value:row.id,label:row.name}))]" aria-label="SmartArt 类别" /></FormItem>
    </Form>
    <div class="smart-art-groups"><section v-for="group in groups" :key="group.id"><div :style="{color:token.colorTextSecondary}">{{ group.name }}</div><div class="smart-art-layouts"><Button v-for="item in group.entries" :key="item.galleryId" :disabled="disabled" :title="item.name" @click="insert(item.id)">{{ item.name }}</Button></div></section></div>
  </div>
</template>
<style scoped>
.smart-art-picker { display: flex; flex-direction: column; box-sizing: border-box; width: 440px; max-width: 100%; min-height: 0; padding: 8px; }
.smart-art-picker > :deep(.ant-form) { flex: 0 0 auto; }
.smart-art-picker :deep(.ant-form-item) { margin-bottom: 8px; }
.smart-art-groups { flex: 1 1 auto; min-height: 0; max-height: min(480px, 65vh); overflow-x: hidden; overflow-y: auto; overscroll-behavior: contain; }
.smart-art-groups section { margin-bottom: 10px; }
.smart-art-layouts { display: grid; grid-template-columns: repeat(2,minmax(0,1fr)); gap: 4px; margin-top: 5px; }
.smart-art-layouts :deep(button) { overflow: hidden; text-overflow: ellipsis; }
</style>
