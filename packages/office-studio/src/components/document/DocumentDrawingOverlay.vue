<script setup lang="ts">
import { DocDrawingKind } from '../../domain/document-kinds'
import {computed} from 'vue'
import {Button,Space,Tooltip,theme} from 'antdv-next'
import type {MenuItemType} from 'antdv-next'
import type {DocumentCanvasDrawing} from '../../features/document/controllers/document-drawing-canvas'
import type {DocumentDrawingUiTarget} from '../../features/document/controllers/document-drawing-interaction'
import type {DocumentViewport} from '../../features/document/rendering/document-scene'
import {sceneOffset} from '../../features/document/rendering/document-scene'
import type {DocumentLayout} from '../../features/document/layout/document-layout-types'
import DocumentDrawingContextMenu from './DocumentDrawingContextMenu.vue'
const props=defineProps<{objects:readonly DocumentCanvasDrawing[];layout:DocumentLayout;viewport:DocumentViewport;disabled?:boolean;inactive?:boolean;target:DocumentDrawingUiTarget;owner:string;contextPoint?:{x:number;y:number}}>()
type Arrange='front'|'back'|'forward'|'backward'
const emit=defineEmits<{group:[target:DocumentDrawingUiTarget];ungroup:[target:DocumentDrawingUiTarget];format:[target:DocumentDrawingUiTarget];remove:[target:DocumentDrawingUiTarget];arrange:[value:Arrange,target:DocumentDrawingUiTarget];focus:[target:DocumentDrawingUiTarget];'close-context':[target:DocumentDrawingUiTarget]}>()
let pressed:DocumentDrawingUiTarget|undefined
const {token}=theme.useToken(),style=computed(()=>{const first=props.objects[0];if(!first)return {};const offset=sceneOffset(props.layout,props.viewport),scale=props.viewport.zoom/100;return {left:`${Math.max(8,Math.min(props.viewport.width-340,offset.x+first.x*scale))}px`,top:`${Math.max(6,offset.y+first.y*scale-38)}px`,background:token.value.colorBgElevated,borderColor:token.value.colorBorderSecondary}})
const layers=[{value:'forward',label:'前移一层'},{value:'backward',label:'后移一层'},{value:'front',label:'置于顶层'},{value:'back',label:'置于底层'}]as const
const items=computed<MenuItemType[]>(()=>[
  ...(props.objects.length>1?[{key:'group',label:'组合',disabled:props.disabled}]:[]),
  ...(props.objects.length&&props.objects.every(object=>object.ref.kind===DocDrawingKind.Group)?[{key:'ungroup',label:'取消组合',disabled:props.disabled}]:[]),
  ...(props.objects.length===1&&props.objects[0]?.ref.kind===DocDrawingKind.Chart?[{key:'format',label:'编辑图表',disabled:props.disabled}]:[]),
  ...layers.map(item=>({key:item.value,label:item.label,disabled:props.disabled})),{type:'divider'},{key:'remove',label:'删除',disabled:props.disabled},
])
function action(key:string,target=pressed??props.target){
  pressed=undefined
  if(props.disabled||props.inactive)return
  if(key==='group'&&props.objects.length>1)emit('group',target)
  else if(key==='ungroup'&&props.objects.every(object=>object.ref.kind===DocDrawingKind.Group))emit('ungroup',target)
  else if(key==='format'&&props.objects.length===1&&props.objects[0]?.ref.kind===DocDrawingKind.Chart)emit('format',target)
  else if(key==='remove')emit('remove',target)
  else if(layers.some(item=>item.value===key))emit('arrange',key as Arrange,target)
}
</script>
<template>
  <div v-if="objects.length&&!inactive" class="document-drawing-toolbar" :style="style" role="toolbar" aria-label="绘图组合工具栏" @pointerdown.capture="pressed=target" @pointerdown.stop @pointercancel="pressed=undefined">
    <Space :size="2" wrap><Button v-if="objects.length>1" size="small" :disabled="disabled" @click="action('group')">组合</Button>
      <Button v-if="objects.every(object=>object.ref.kind===DocDrawingKind.Group)" size="small" :disabled="disabled" @click="action('ungroup')">取消组合</Button>
      <Button v-if="objects.length===1&&objects[0]?.ref.kind===DocDrawingKind.Chart" size="small" :disabled="disabled" @click="action('format')">编辑图表</Button>
      <Tooltip v-for="item in layers" :key="item.value" :title="item.label"><Button size="small" :disabled="disabled" @click="action(item.value)">{{item.label}}</Button></Tooltip>
      <Button size="small" danger :disabled="disabled" @click="action('remove')">删除</Button>
    </Space>
  </div>
  <DocumentDrawingContextMenu v-if="contextPoint&&objects.length&&!inactive" :point="contextPoint" :target="target" :owner="owner" :items="items" label="绘图右键菜单"
    @action="action" @close="value=>emit('close-context',value)" @focus="value=>emit('focus',value)" />
</template>
<style scoped>.document-drawing-toolbar{position:absolute;z-index:6;border:1px solid;padding:3px;border-radius:6px;max-width:calc(100% - 16px)}</style>
