<script setup lang="ts">
import { computed, ref, watch } from 'vue'
import { Button, Dropdown, Menu, Tooltip, theme } from 'antdv-next'
import { Crop, ImagePlus, RotateCcw, Settings2, Trash2, Layers, AlignHorizontalJustifyCenter } from 'lucide-vue-next'
import type { MenuItemType } from 'antdv-next'
import type { DocumentImageFrame } from '../../features/document/layout/document-image-layout'
import type { DocumentImage } from '../../features/document/model/document-model'
import { sceneOffset, type DocumentViewport } from '../../features/document/rendering/document-scene'
import type { DocumentLayout } from '../../features/document/layout/document-layout-types'
import type { DocumentImageArrange } from '../../features/document/images/document-image-model'
import { DOCUMENT_IMAGE_ALIGN_TYPES, type DocumentImageAlign } from '../../features/document/images/document-image-batch'
import type { DocumentDrawingUiTarget } from '../../features/document/controllers/document-drawing-interaction'
import DocumentDrawingContextMenu from './DocumentDrawingContextMenu.vue'
import '../../platform/ribbon/office-menu-popup.css'

const props = defineProps<{ image?: DocumentImage; rectangle?: DocumentImageFrame; rotationAbove?: boolean; selectedCount?: number; layout: DocumentLayout; viewport: DocumentViewport; disabled?: boolean; geometryDisabled?: boolean; geometryReason?: string; arrangeDisabled?: boolean; inactive?: boolean; contextPoint?: { x: number; y: number }; target:DocumentDrawingUiTarget;owner:string }>()
const emit = defineEmits<{ edit: [mode: 'edit' | 'crop' | 'replace',target:DocumentDrawingUiTarget]; remove: [target:DocumentDrawingUiTarget]; reset: [target:DocumentDrawingUiTarget]; arrange: [value: DocumentImageArrange,target:DocumentDrawingUiTarget]; align: [value: DocumentImageAlign,target:DocumentDrawingUiTarget]; focus: [target:DocumentDrawingUiTarget]; 'close-context': [target:DocumentDrawingUiTarget] }>()
const { token } = theme.useToken()
const count = computed(() => props.selectedCount ?? (props.image ? 1 : 0)), multiple = computed(() => count.value > 1)
const arrangeOpen = ref(false), alignOpen = ref(false)
let pressed:DocumentDrawingUiTarget|undefined,arrangeTarget:DocumentDrawingUiTarget|undefined,alignTarget:DocumentDrawingUiTarget|undefined
const toolbarStyle = computed(() => {
  const image = props.rectangle
  if (!image) return { display: 'none' }
  const scale = props.viewport.zoom / 100, offset = sceneOffset(props.layout, props.viewport)
  const x = offset.x + image.x * scale, y = offset.y + image.y * scale, width = image.width * scale, height = image.height * scale
  if (x + width < 0 || x > props.viewport.width || y + height < 0 || y > props.viewport.height) return { display: 'none' }
  return { left: `${Math.max(8, Math.min(x, props.viewport.width - 260))}px`, top: `${Math.max(8, Math.min(y - (props.rotationAbove ? 90 : 68), props.viewport.height - 40))}px`,
    maxWidth: `${Math.max(100, props.viewport.width - 16)}px`, color: token.value.colorText, background: token.value.colorBgElevated,
    borderColor: token.value.colorBorder, boxShadow: token.value.boxShadowSecondary }
})
const arrangeItems = computed<MenuItemType[]>(() => [
  { key: 'front', label: '置于顶层', disabled: props.disabled || props.arrangeDisabled }, { key: 'forward', label: '上移一层', disabled: props.disabled || props.arrangeDisabled },
  { key: 'back', label: '置于底层', disabled: props.disabled || props.arrangeDisabled }, { key: 'backward', label: '下移一层', disabled: props.disabled || props.arrangeDisabled },
])
const alignLabels: Array<[DocumentImageAlign, string]> = [
  [DOCUMENT_IMAGE_ALIGN_TYPES.left, '左对齐'], [DOCUMENT_IMAGE_ALIGN_TYPES.center, '水平居中'], [DOCUMENT_IMAGE_ALIGN_TYPES.right, '右对齐'],
  [DOCUMENT_IMAGE_ALIGN_TYPES.top, '顶部对齐'], [DOCUMENT_IMAGE_ALIGN_TYPES.middle, '垂直居中'], [DOCUMENT_IMAGE_ALIGN_TYPES.bottom, '底部对齐'],
  [DOCUMENT_IMAGE_ALIGN_TYPES.horizon, '水平分布'], [DOCUMENT_IMAGE_ALIGN_TYPES.vertical, '垂直分布'],
]
const alignItems = computed<MenuItemType[]>(() => alignLabels.map(([value, label]) => ({ key: `align-${value}`, label,
  disabled: props.disabled || props.geometryDisabled || count.value < 2 || (value === '7' || value === '8') && count.value < 3 })))
function returnFocus(target:DocumentDrawingUiTarget) { emit('focus',target) }
function closeMenus() { arrangeOpen.value = false; alignOpen.value = false }
function menuOpen(kind:'arrange'|'align',open:boolean){
  const target=kind==='arrange'?arrangeTarget:alignTarget
  if(kind==='arrange'){arrangeOpen.value=open;if(open)arrangeTarget=pressed??props.target}else{alignOpen.value=open;if(open)alignTarget=pressed??props.target}
  pressed=undefined
  if(!open&&target)returnFocus(target)
}
function arrange(key: string | number,target=arrangeTarget??pressed??props.target) {
  pressed=undefined
  if (['front', 'forward', 'back', 'backward'].includes(String(key)) && !props.disabled && !props.inactive && !props.arrangeDisabled) {
    closeMenus(); emit('arrange', key as DocumentImageArrange,target); returnFocus(target)
  }
}
function align(key: string | number,target=alignTarget??pressed??props.target) {
  pressed=undefined
  const value = alignLabels.find(([value]) => key === `align-${value}`)?.[0]
  if (!value || props.disabled || props.inactive || props.geometryDisabled || count.value < 2 || (value === '7' || value === '8') && count.value < 3) return
  closeMenus(); emit('align', value,target); returnFocus(target)
}
const contextItems = computed<MenuItemType[]>(() => [
  ...(!multiple.value ? [
    { key: 'edit', label: '编辑图片', disabled: props.disabled }, { key: 'crop', label: '裁剪图片', disabled: props.disabled },
    { key: 'replace', label: '替换图片', disabled: props.disabled }, { key: 'reset', label: '重置尺寸与裁剪', disabled: props.disabled || !props.image?.intrinsicWidth || !props.image?.intrinsicHeight },
  ] : []),
  { key: 'arrange', label: '排列', disabled: props.disabled || props.arrangeDisabled, popupClassName: 'office-command-submenu', children: arrangeItems.value },
  ...(multiple.value ? [{ key: 'align', label: '对齐与分布', disabled: props.disabled || props.geometryDisabled, popupClassName: 'office-command-submenu', children: alignItems.value }] : []),
  { type: 'divider' }, { key: 'remove', label: multiple.value ? '删除选中的图片' : '删除图片', disabled: props.disabled },
])
function contextAction(key: string,target:DocumentDrawingUiTarget) {
  if (props.disabled||props.inactive) return
  if (!multiple.value && (key === 'edit' || key === 'crop' || key === 'replace')) emit('edit', key,target)
  else if (key === 'remove') emit('remove',target)
  else if (!multiple.value && key === 'reset' && props.image?.intrinsicWidth && props.image?.intrinsicHeight) emit('reset',target)
  else if (String(key).startsWith('align-')) align(key,target)
  else arrange(key,target)
}
function toolbarAction(key:'edit'|'crop'|'replace'|'remove'|'reset'){const target=pressed??props.target;pressed=undefined;contextAction(key,target)}
function escapeMenu(event:KeyboardEvent,kind:'arrange'|'align'){if(event.defaultPrevented||event.isComposing||event.keyCode===229||event.key!=='Escape')return;event.preventDefault();event.stopPropagation();menuOpen(kind,false)}
watch(() => [props.inactive, props.disabled, props.selectedCount, props.rectangle,props.target], closeMenus,{flush:'sync'})
</script>

<template>
  <div v-if="image && rectangle && count && !inactive" class="document-image-toolbar" :style="toolbarStyle" role="toolbar" aria-label="图片操作" data-document-image-toolbar @pointerdown.capture="pressed=target" @pointerdown.stop @pointercancel="pressed=undefined">
    <span v-if="multiple" class="document-image-count" data-document-image-selection-count>已选 {{ count }} 张</span>
    <template v-if="!multiple">
      <Tooltip title="编辑图片"><Button size="small" type="text" aria-label="编辑图片" :disabled="disabled" @click="toolbarAction('edit')"><template #icon><Settings2 :size="16" /></template></Button></Tooltip>
      <Tooltip title="裁剪图片"><Button size="small" type="text" aria-label="裁剪图片" :disabled="disabled" @click="toolbarAction('crop')"><template #icon><Crop :size="16" /></template></Button></Tooltip>
    </template>
    <Tooltip :title="multiple ? '删除选中的图片' : '删除图片'"><Button size="small" type="text" :aria-label="multiple ? '删除选中的图片' : '删除图片'" :disabled="disabled" @click="toolbarAction('remove')"><template #icon><Trash2 :size="16" /></template></Button></Tooltip>
    <template v-if="!multiple">
      <Tooltip title="恢复原始尺寸与裁剪"><Button size="small" type="text" aria-label="重置图片" :disabled="disabled || !image.intrinsicWidth || !image.intrinsicHeight" @click="toolbarAction('reset')"><template #icon><RotateCcw :size="16" /></template></Button></Tooltip>
      <Tooltip title="替换图片"><Button size="small" type="text" aria-label="替换图片" :disabled="disabled" @click="toolbarAction('replace')"><template #icon><ImagePlus :size="16" /></template></Button></Tooltip>
    </template>
    <Dropdown :open="arrangeOpen" :trigger="['click']" :disabled="disabled || arrangeDisabled" :auto-focus="true" @open-change="value => menuOpen('arrange',value)">
      <Tooltip :title="arrangeDisabled ? '排列需要同一内容容器中的图片' : '排列图片'"><Button size="small" type="text" aria-label="排列图片" :disabled="disabled || arrangeDisabled"><template #icon><Layers :size="16" /></template></Button></Tooltip>
      <template #popupRender><div :data-document-drawing-owner="owner"><Menu class="office-command-menu" :items="arrangeItems" :selectable="false" @click="value => arrange(value.key)" @keydown="escapeMenu($event,'arrange')" /></div></template>
    </Dropdown>
    <Dropdown v-if="multiple" :open="alignOpen" :trigger="['click']" :disabled="disabled || geometryDisabled" :auto-focus="true" @open-change="value => menuOpen('align',value)">
      <Tooltip :title="geometryDisabled ? geometryReason : '对齐与分布'"><Button size="small" type="text" aria-label="对齐与分布" :disabled="disabled || geometryDisabled"><template #icon><AlignHorizontalJustifyCenter :size="16" /></template></Button></Tooltip>
      <template #popupRender><div :data-document-drawing-owner="owner"><Menu class="office-command-menu" :items="alignItems" :selectable="false" @click="value => align(value.key)" @keydown="escapeMenu($event,'align')" /></div></template>
    </Dropdown>
  </div>
  <DocumentDrawingContextMenu v-if="contextPoint && image && count && !inactive" :point="contextPoint" :target="target" :owner="owner" :items="contextItems" label="图片右键菜单"
    @action="contextAction" @close="value=>emit('close-context',value)" @focus="value=>emit('focus',value)" />
</template>

<style scoped>
.document-image-toolbar { position: absolute; z-index: 6; display: flex; align-items: center; gap: 2px; padding: 3px; border: 1px solid; border-radius: 6px; overflow-x: auto; }
.document-image-context-anchor { position: absolute; width: 1px; height: 1px; pointer-events: none; }
.document-image-context { width: max-content; min-width: min(200px, calc(100vw - 32px)); max-width: calc(100vw - 32px); border-radius: 6px; }
.document-image-count { padding: 0 6px; white-space: nowrap; }
</style>
