<script setup lang="ts">
import { computed, ref, watch } from 'vue'
import { Button, Dropdown, Menu, Space, Tooltip, theme } from 'antdv-next'
import type { MenuItemType } from 'antdv-next'
import '../../platform/ribbon/office-menu-popup.css'
import { ArrowDown, ArrowUp, ChevronsDown, ChevronsUp, Settings2, TextCursorInput, Trash2 } from 'lucide-vue-next'
import type { DocumentLayoutShape } from '../../features/document/layout/document-shape-layout'
import type { DocumentViewport } from '../../features/document/rendering/document-scene'
import { sceneOffset } from '../../features/document/rendering/document-scene'
import type { DocumentLayout } from '../../features/document/layout/document-layout-types'
import type { DocumentDrawingUiTarget } from '../../features/document/controllers/document-drawing-interaction'
import DocumentDrawingContextMenu from './DocumentDrawingContextMenu.vue'
type Arrange='front'|'forward'|'backward'|'back'
type Wrap='inline'|'wrapSquare'|'wrapTopAndBottom'|'behindText'|'inFrontOfText'
const props=defineProps<{shape?:DocumentLayoutShape;layout:DocumentLayout;viewport:DocumentViewport;visible?:boolean;disabled?:boolean;inactive?:boolean;target:DocumentDrawingUiTarget;owner:string;contextPoint?:{x:number;y:number}}>()
const emit=defineEmits<{format:[target:DocumentDrawingUiTarget];text:[target:DocumentDrawingUiTarget];remove:[target:DocumentDrawingUiTarget];arrange:[value:Arrange,target:DocumentDrawingUiTarget];wrap:[value:Wrap,target:DocumentDrawingUiTarget];focus:[target:DocumentDrawingUiTarget];'close-context':[target:DocumentDrawingUiTarget]}>()
let pressed:DocumentDrawingUiTarget|undefined,wrapTarget:DocumentDrawingUiTarget|undefined
const wrapOpen=ref(false)
const {token}=theme.useToken(),style=computed(()=>{if(!props.shape)return {};const offset=sceneOffset(props.layout,props.viewport),scale=props.viewport.zoom/100
  return {left:`${Math.max(8,Math.min(props.viewport.width-285,offset.x+props.shape.x*scale))}px`,top:`${Math.max(6,offset.y+props.shape.y*scale-40)}px`,background:token.value.colorBgElevated,borderColor:token.value.colorBorderSecondary,boxShadow:token.value.boxShadowSecondary}})
const wrapping=computed<MenuItemType[]>(()=>[{key:'wrap-inline',label:'嵌入型'},{key:'wrap-wrapSquare',label:'四周型'},{key:'wrap-wrapTopAndBottom',label:'上下型'},{key:'wrap-behindText',label:'衬于文字下方'},{key:'wrap-inFrontOfText',label:'浮于文字上方'}].map(item=>({...item,disabled:props.disabled})))
const layers=[{key:'forward',label:'前移一层',icon:ArrowUp},{key:'backward',label:'后移一层',icon:ArrowDown},{key:'front',label:'置于顶层',icon:ChevronsUp},{key:'back',label:'置于底层',icon:ChevronsDown}]as const
const items=computed<MenuItemType[]>(()=>[
  {key:'format',label:'设置形状格式',disabled:props.disabled},...(!props.shape?.shape.shapeData?.connector?[{key:'text',label:'编辑形状文字',disabled:props.disabled}]:[]),
  {key:'wrapping',label:'环绕',disabled:props.disabled,children:wrapping.value,popupClassName:'office-command-submenu'},
  ...layers.map(item=>({key:item.key,label:item.label,disabled:props.disabled})),{type:'divider'},{key:'remove',label:'删除形状',disabled:props.disabled},
])
function action(key:string,target=pressed??props.target){
  pressed=undefined
  if(props.disabled||props.inactive)return
  if(key==='format')emit('format',target)
  else if(key==='text'&&!props.shape?.shape.shapeData?.connector)emit('text',target)
  else if(key==='remove'){emit('remove',target);emit('focus',target)}
  else if(layers.some(item=>item.key===key)){emit('arrange',key as Arrange,target);emit('focus',target)}
  else if(wrapping.value.some(item=>item&&'key'in item&&item.key===key))emit('wrap',key.slice(5)as Wrap,target)
}
function openWrap(open:boolean){wrapOpen.value=open;if(open){wrapTarget=pressed??props.target;pressed=undefined}else if(wrapTarget)emit('focus',wrapTarget)}
function wrapAction(key:string|number){const target=wrapTarget??props.target;wrapOpen.value=false;action(String(key),target);emit('focus',target)}
function escapeWrap(event:KeyboardEvent){if(event.defaultPrevented||event.isComposing||event.keyCode===229||event.key!=='Escape')return;event.preventDefault();event.stopPropagation();openWrap(false)}
watch(()=>[props.target,props.disabled,props.inactive,props.visible],()=>{wrapOpen.value=false},{flush:'sync'})
</script>
<template>
  <div v-if="shape&&visible&&!inactive" class="document-shape-toolbar" :style="style" role="toolbar" aria-label="形状浮动工具栏" @pointerdown.capture="pressed=target" @pointerdown.stop @pointercancel="pressed=undefined">
    <Space :size="2" wrap><Tooltip title="设置格式"><Button type="text" size="small" :disabled="disabled" aria-label="设置形状格式" @mousedown.prevent @click="action('format')"><template #icon><Settings2 :size="16" /></template></Button></Tooltip>
      <Tooltip v-if="!shape.shape.shapeData?.connector" title="编辑文字"><Button type="text" size="small" :disabled="disabled" aria-label="编辑形状文字" @mousedown.prevent @click="action('text')"><template #icon><TextCursorInput :size="16" /></template></Button></Tooltip>
      <Dropdown :open="wrapOpen" :trigger="['click']" :auto-focus="true" :disabled="disabled" @open-change="openWrap"><Button size="small" :disabled="disabled" @mousedown.prevent>环绕</Button>
        <template #popupRender><div :data-document-drawing-owner="owner"><Menu class="office-command-menu" :items="wrapping" :selected-keys="['wrap-'+shape.shape.placement.wrappingStyle]" @click="value=>wrapAction(value.key)" @keydown="escapeWrap" /></div></template>
      </Dropdown>
      <Tooltip v-for="item in layers" :key="item.key" :title="item.label"><Button type="text" size="small" :disabled="disabled" :aria-label="item.label" @mousedown.prevent @click="action(item.key)"><template #icon><component :is="item.icon" :size="16" /></template></Button></Tooltip>
      <Tooltip title="删除形状"><Button type="text" size="small" :disabled="disabled" aria-label="删除形状" @mousedown.prevent @click="action('remove')"><template #icon><Trash2 :size="16" /></template></Button></Tooltip>
    </Space>
  </div>
  <DocumentDrawingContextMenu v-if="contextPoint&&shape&&!inactive" :point="contextPoint" :target="target" :owner="owner" :items="items" label="形状右键菜单"
    @action="action" @close="value=>emit('close-context',value)" @focus="value=>emit('focus',value)" />
</template>
<style scoped>.document-shape-toolbar{position:absolute;z-index:5;padding:3px;border:1px solid;border-radius:6px;max-width:calc(100% - 16px)}</style>
