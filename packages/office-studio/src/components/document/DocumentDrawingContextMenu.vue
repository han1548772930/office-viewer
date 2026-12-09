<script setup lang="ts">
import { Dropdown, Menu } from 'antdv-next'
import type { MenuItemType } from 'antdv-next'
import type { DocumentDrawingUiTarget } from '../../features/document/controllers/document-drawing-interaction'
import '../../platform/ribbon/office-menu-popup.css'
const props=defineProps<{point:{x:number;y:number};target:DocumentDrawingUiTarget;owner:string;items:MenuItemType[];label:string}>()
const emit=defineEmits<{action:[key:string,target:DocumentDrawingUiTarget];close:[target:DocumentDrawingUiTarget];focus:[target:DocumentDrawingUiTarget]}>()
// Keep the original selection even when a command or an outside event reenters Vue.
const openedTarget=props.target
function close(){emit('close',openedTarget);emit('focus',openedTarget)}
function action(key:string|number){emit('focus',openedTarget);emit('action',String(key),openedTarget);emit('close',openedTarget)}
function keydown(event:KeyboardEvent){
  if(event.defaultPrevented||event.isComposing||event.keyCode===229||event.key!=='Escape'||event.ctrlKey||event.metaKey||event.altKey)return
  event.preventDefault();event.stopPropagation();close()
}
</script>
<template>
  <Dropdown :open="true" :trigger="['click']" :auto-focus="true" placement="bottomLeft" destroy-on-hidden @open-change="value=>{if(!value)close()}">
    <span class="document-drawing-context-anchor" :style="{left:point.x+'px',top:point.y+'px'}" aria-hidden="true" />
    <template #popupRender><div class="document-drawing-context" :aria-label="label" :data-document-drawing-owner="owner" @pointerdown.stop @contextmenu.prevent @keydown="keydown">
      <Menu class="office-command-menu" :items="items" :selectable="false" @click="value=>action(value.key)" />
    </div></template>
  </Dropdown>
</template>
<style scoped>
.document-drawing-context-anchor{position:absolute;width:1px;height:1px;pointer-events:none}
.document-drawing-context{width:max-content;min-width:min(200px,calc(100vw - 32px));max-width:calc(100vw - 32px);border-radius:6px}
</style>
