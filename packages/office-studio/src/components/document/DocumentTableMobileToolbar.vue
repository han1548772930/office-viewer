<script setup lang="ts">
import { computed, ref, useId, watch } from 'vue'
import { Button, Drawer, Menu, Tabs } from 'antdv-next'
import { PaintBucket, Palette } from 'lucide-vue-next'
import type { DocumentModel } from '../../domain/model'
import type { DocumentCommand } from '../../features/document/commands/document-commands'
import type { DocumentTableActionState } from '../../features/document/commands/table-commands'
import { DOCUMENT_TABLE_COMMAND_IDS, type DocumentTableCommand } from '../../features/document/commands/table-command-types'
import type { DocumentTableCellRange } from '../../features/document/model/document-table-grid'
import type { DocumentSelection, RunPatch } from '../../features/document/model/document-model'
import { documentUsesTraditionalPagination } from '../../features/document/model/document-paragraph-pagination'
import type { DocumentPermissionContext } from '../../features/document/permissions/document-permissions'
import { createRibbonMenuModel, ribbonMenuInvocation } from '../../platform/ribbon/ribbon-command-menu'
import type { RibbonItem } from '../../platform/ribbon/ribbon-schema'
import RibbonEditableSelect from '../../platform/ribbon/RibbonEditableSelect.vue'
import DocumentColorControl from './DocumentColorControl.vue'
import DocumentTableColorControl from './DocumentTableColorControl.vue'
import DocumentTableFloatingBorderPanel from './DocumentTableFloatingBorderPanel.vue'
import DocumentTableFloatingTextPanel from './DocumentTableFloatingTextPanel.vue'
import { documentCommandFromRibbon } from './document-ribbon'
import { createDocumentTableRibbon } from './document-table-ribbon'

type Border = NonNullable<Extract<DocumentTableCommand, { id: 'doc.command.table-set-border' }>['border']>
const props = defineProps<{ model: DocumentModel; selection: DocumentSelection; permission: DocumentPermissionContext;
  tableId: string; range: DocumentTableCellRange; marks: RunPatch; align?: string; vertical: 'top' | 'center' | 'bottom';
  border?: Border; background?: string; defaultTextColor: string; textAvailable: boolean;
  fontFamily: RibbonItem; fontSize: RibbonItem; commandLocked?: (id: string) => boolean;
  commandState: (command: DocumentTableCommand) => DocumentTableActionState; popupContainer: () => HTMLElement }>()
const emit = defineEmits<{ command: [command: DocumentCommand, restoreFocus: boolean]; 'font-family': [value: string | number];
  'font-size': [value: string | number]; focus: [] }>()
const id = useId()
const drawer = ref<'style' | 'layout'>()
const activeStyle = ref('text')
const popup = ref<string>()
const target = computed(() => ({ tableId: props.tableId, range: props.range }))
const remove = computed<DocumentTableCommand>(() => ({ id: 'doc.command.table-delete', ...target.value }))
const layoutOrder = ['doc-table-insert', 'doc-table-delete', 'doc-table-merge', 'doc-table-unmerge', 'doc-table-title', 'doc-table-header']
const layout = computed(() => {
  if (drawer.value !== 'layout') return createRibbonMenuModel([])
  const items = createDocumentTableRibbon({ model: props.model, selection: props.selection, permission: props.permission,
    mode: documentUsesTraditionalPagination(props.model) ? 'traditional' : 'modern', floatingToolbarOpen: false,
    disabledCommands: DOCUMENT_TABLE_COMMAND_IDS.filter(id => props.commandLocked?.(id)) })?.groups.flatMap(group => group.items) ?? []
  const actions = layoutOrder.flatMap(id => {
    const item = items.find(entry => entry.id === id && !entry.hidden)
    return item ? [item] : []
  })
  return createRibbonMenuModel(actions)
})
function selectLayout(key: string | number) {
  const invocation = ribbonMenuInvocation(layout.value, String(key))
  const command = invocation && documentCommandFromRibbon(invocation.commandId, invocation.params)
  if (command) emit('command', command, false)
}
function setPopup(key: string, open: boolean) {
  if (open) popup.value = key
  else if (popup.value === key) popup.value = undefined
}
function close(restoreFocus: boolean) {
  drawer.value = undefined
  popup.value = undefined
  activeStyle.value = 'text'
  if (restoreFocus) emit('focus')
}
watch([() => props.model.id, () => props.permission.userId, () => props.tableId, () => props.range.startRow, () => props.range.endRow,
  () => props.range.startColumn, () => props.range.endColumn], () => close(false))
watch(activeStyle, () => { popup.value = undefined })
</script>

<template>
  <Button size="small" type="text" aria-label="表格样式" @click="drawer = 'style'">样式</Button>
  <Button size="small" type="text" aria-label="表格布局" @click="drawer = 'layout'">布局</Button>
  <Button size="small" type="text" danger aria-label="删除表格" :disabled="!commandState(remove).available" @click="emit('command', remove, true)">删除</Button>
  <Drawer :open="!!drawer" :title="drawer === 'layout' ? '表格布局' : '表格样式'" placement="bottom" size="min(420px, calc(100dvh - 16px))"
    :mask="false" :get-container="popupContainer" :focusable="{ focusTriggerAfterClose: false }" destroy-on-hidden @close="close(true)">
    <Menu v-if="drawer === 'layout'" class="office-command-menu" :items="layout.items" mode="inline" :selectable="false" @click="info => selectLayout(info.key)" />
    <div v-else-if="drawer === 'style'" class="document-table-mobile-style">
      <Tabs v-model:active-key="activeStyle" :items="[{ key: 'text', label: '文字格式' }, { key: 'cell', label: '单元格' }]" :animated="false" />
      <template v-if="activeStyle === 'text'">
        <DocumentTableFloatingTextPanel :id="`${id}-mobile-text`" :table-id="tableId" :range="range" :marks="marks" :align="align" :vertical="vertical"
          :text-available="textAvailable" :clear-available="false" part="text" :command-state="commandState" @command="command => emit('command', command, false)" />
        <div class="document-table-mobile-formats">
          <RibbonEditableSelect :item="fontFamily" :input-id="`${id}-mobile-family`" :open="popup === 'family'" :measurement="false"
            @update:open="value => setPopup('family', value)" @execute="value => emit('font-family', value)" />
          <RibbonEditableSelect :item="fontSize" :input-id="`${id}-mobile-size`" :open="popup === 'size'" :measurement="false"
            @update:open="value => setPopup('size', value)" @execute="value => emit('font-size', value)" />
        </div>
        <div class="document-table-mobile-formats">
          <DocumentColorControl title="文字颜色" field="color" :icon="Palette" :default-color="defaultTextColor" :selected-color="marks.color" :disabled="!textAvailable"
            :open="popup === 'color'" @update:open="value => setPopup('color', value)" @insert="params => emit('command', { id: 'doc.command.format-text', ...params }, false)" />
          <DocumentColorControl title="文本高亮颜色" field="highlight" :icon="PaintBucket" default-color="#ffff00" :selected-color="marks.highlight" :disabled="!textAvailable"
            :open="popup === 'highlight'" @update:open="value => setPopup('highlight', value)" @insert="params => emit('command', { id: 'doc.command.format-text', ...params }, false)" />
        </div>
      </template>
      <template v-else>
        <DocumentTableFloatingTextPanel :id="`${id}-mobile-cell`" :table-id="tableId" :range="range" :marks="marks" :vertical="vertical" :text-available="false"
          :clear-available="false" part="vertical" :command-state="commandState" @command="command => emit('command', command, false)" />
        <DocumentTableColorControl title="背景色" field="background" :icon="PaintBucket" default-color="#ffffff" :selected-color="background"
          :table-id="tableId" :range="range" :disabled="!commandState({ id: 'doc.command.table-set-background', ...target, color: background ?? '#ffffff' }).available"
          :open="popup === 'background'" @update:open="value => setPopup('background', value)" @insert="params => emit('command', { id: 'doc.command.table-set-background', ...params }, false)" />
        <DocumentTableFloatingBorderPanel :id="`${id}-mobile-border`" :table-id="tableId" :range="range" :border="border" :command-state="commandState" mobile
          @command="command => emit('command', command, false)" />
      </template>
    </div>
  </Drawer>
</template>

<style scoped>
.document-table-mobile-style { display: grid; gap: 8px; --ribbon-selector-height: 32px; }
.document-table-mobile-formats { display: flex; flex-wrap: wrap; align-items: center; gap: 8px; }
.document-table-mobile-formats > * { min-width: 88px; }
</style>
