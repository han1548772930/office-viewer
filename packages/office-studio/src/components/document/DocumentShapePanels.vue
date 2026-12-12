<script setup lang="ts">
import { Alert, Button, Modal } from 'antdv-next'
import type { useDocumentShapes } from './use-document-shapes'
import SheetShapeFormatPanel from '../spreadsheet/SheetShapeFormatPanel.vue'
import SheetShapePicker from '../spreadsheet/SheetShapePicker.vue'
import SheetShapeTextDialog from '../spreadsheet/SheetShapeTextDialog.vue'
import DocumentShapePlacementControl from './DocumentShapePlacementControl.vue'
import DocumentShapeObjectList from './DocumentShapeObjectList.vue'
import DocumentSmartArtPanel from './DocumentSmartArtPanel.vue'
import { DOCUMENT_SHAPE_UI_COMMANDS as UI } from '../../api/document-shape-editors'
const props=defineProps<{editor:ReturnType<typeof useDocumentShapes>}>()
const {selected,selectedId,viewable,graphics,formatOpen,objectsOpen,pickerOpen,textOpen,smartArtOpen,error,textValue,busy}=props.editor
</script>
<template>
  <SheetShapeFormatPanel :open="formatOpen" :shape="graphics" :show-placement="false" :disabled="!editor.editable()||!editor.current()" :busy="busy" :error="error"
    @patch="editor.patch" @text-patch="editor.textPatch" @rotate="editor.rotate" @picture="editor.picture" @text="editor.show('text')" @close="editor.closeFormat" @closed="editor.closed">
    <template #placement><DocumentShapePlacementControl v-if="selected" :placement="selected.placement" :disabled="!editor.editable()||!editor.current()" @change="editor.placement" /><Button v-if="selected?.shapeData?.smartArt" :disabled="!editor.editable()||!editor.current()" @click="editor.show('smart-art')">编辑 SmartArt</Button></template>
  </SheetShapeFormatPanel>
  <DocumentShapeObjectList :open="objectsOpen" :shapes="viewable" :selected-id="selectedId" :editable="editor.editable" @select="editor.select" @close="editor.closeObjects" @closed="editor.closed"
    @patch="(id,patch)=>{if(editor.select(id))editor.patch(patch)}" @arrange="(id,arrange)=>{if(editor.select(id))editor.dispatch('doc.command.arrange-shapes',{shapeIds:[id],arrange})}" />
  <Modal :closable="{ afterClose: editor.closed }" :open="pickerOpen" title="插入形状" :footer="null" :width="450" @cancel="editor.close">
    <Alert v-if="error" :message="error" type="error" show-icon /><SheetShapePicker allow-smart-art :disabled="!editor.canInsert.value" @insert="input=>editor.dispatch(UI.insert,input)" />
  </Modal>
  <SheetShapeTextDialog :open="textOpen" :value="textValue" :error="error" :disabled="!editor.editable()||!editor.current()" @update:value="textValue=$event" @confirm="editor.textConfirm" @cancel="editor.close" @closed="editor.closed" />
  <DocumentSmartArtPanel :open="smartArtOpen" :data="selected?.shapeData?.smartArt" :disabled="busy||!editor.editable()||!editor.current()" :error="error" :user-id="editor.userId.value" @operation="editor.smartArt" @convert="editor.convert" @close="editor.close" @closed="editor.closed" />
  <Alert v-if="error&&!formatOpen&&!textOpen&&!pickerOpen" class="document-shape-error" :message="error" type="error" show-icon closable @close="error=''" />
</template>
<style scoped>.document-shape-error{position:fixed;z-index:1200;inset-inline-end:20px;bottom:36px;max-width:min(480px,calc(100vw - 40px))}</style>
