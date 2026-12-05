<script setup lang="ts">
import { computed } from 'vue'
import { Button, Dropdown, Space, Tooltip, theme } from 'antdv-next'
import type { MenuProps } from 'antdv-next'
import '../../platform/ribbon/office-menu-popup.css'
import { ArrowDown, ArrowUp, ChevronsDown, ChevronsUp, Settings2, TextCursorInput, Trash2 } from 'lucide-vue-next'
import type { DocumentLayoutShape } from '../../features/document/layout/document-shape-layout'
import type { DocumentViewport } from '../../features/document/rendering/document-scene'
import { sceneOffset } from '../../features/document/rendering/document-scene'
import type { DocumentLayout } from '../../features/document/layout/document-layout-types'
const props=defineProps<{shape?:DocumentLayoutShape;layout:DocumentLayout;viewport:DocumentViewport;visible?:boolean;disabled?:boolean}>()
const emit=defineEmits<{(event:'format'):void;(event:'text'):void;(event:'remove'):void;(event:'arrange',value:'front'|'forward'|'backward'|'back'):void;(event:'wrap',value:'inline'|'wrapSquare'|'wrapTopAndBottom'|'behindText'|'inFrontOfText'):void}>()
const {token}=theme.useToken(),style=computed(()=>{if(!props.shape)return {};const offset=sceneOffset(props.layout,props.viewport),scale=props.viewport.zoom/100
  return {left:`${Math.max(8,Math.min(props.viewport.width-285,offset.x+props.shape.x*scale))}px`,top:`${Math.max(6,offset.y+props.shape.y*scale-40)}px`,background:token.value.colorBgElevated,borderColor:token.value.colorBorderSecondary,boxShadow:token.value.boxShadowSecondary}})
const wrapping:MenuProps['items']=[{key:'inline',label:'嵌入型'},{key:'wrapSquare',label:'四周型'},{key:'wrapTopAndBottom',label:'上下型'},{key:'behindText',label:'衬于文字下方'},{key:'inFrontOfText',label:'浮于文字上方'}]
</script>
<template>
  <div v-if="shape&&visible" class="document-shape-toolbar" :style="style" role="toolbar" aria-label="形状浮动工具栏" @pointerdown.stop>
    <Space :size="2" wrap><Tooltip title="设置格式"><Button type="text" size="small" :disabled="disabled" aria-label="设置形状格式" @click="emit('format')"><template #icon><Settings2 :size="16" /></template></Button></Tooltip>
      <Tooltip v-if="!shape.shape.shapeData?.connector" title="编辑文字"><Button type="text" size="small" :disabled="disabled" aria-label="编辑形状文字" @click="emit('text')"><template #icon><TextCursorInput :size="16" /></template></Button></Tooltip>
      <Dropdown :menu="{rootClass:'office-command-menu',items:wrapping,selectedKeys:[shape.shape.placement.wrappingStyle],onClick:({key})=>emit('wrap',key as 'inline'|'wrapSquare'|'wrapTopAndBottom'|'behindText'|'inFrontOfText')}" :disabled="disabled"><Button size="small" :disabled="disabled">环绕</Button></Dropdown>
      <Tooltip v-for="item in [{key:'forward',label:'前移一层',icon:ArrowUp},{key:'backward',label:'后移一层',icon:ArrowDown},{key:'front',label:'置于顶层',icon:ChevronsUp},{key:'back',label:'置于底层',icon:ChevronsDown}] as const" :key="item.key" :title="item.label"><Button type="text" size="small" :disabled="disabled" :aria-label="item.label" @click="emit('arrange',item.key)"><template #icon><component :is="item.icon" :size="16" /></template></Button></Tooltip>
      <Tooltip title="删除形状"><Button type="text" size="small" :disabled="disabled" aria-label="删除形状" @click="emit('remove')"><template #icon><Trash2 :size="16" /></template></Button></Tooltip>
    </Space>
  </div>
</template>
<style scoped>.document-shape-toolbar{position:absolute;z-index:5;padding:3px;border:1px solid;border-radius:6px;max-width:calc(100% - 16px)}</style>
