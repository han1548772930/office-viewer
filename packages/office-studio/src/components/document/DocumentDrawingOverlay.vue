<script setup lang="ts">
import {computed} from 'vue'
import {Button,Space,Tooltip,theme} from 'antdv-next'
import type {DocumentCanvasDrawing} from '../../features/document/controllers/document-drawing-canvas'
import type {DocumentViewport} from '../../features/document/rendering/document-scene'
import {sceneOffset} from '../../features/document/rendering/document-scene'
import type {DocumentLayout} from '../../features/document/layout/document-layout-types'
const props=defineProps<{objects:readonly DocumentCanvasDrawing[];layout:DocumentLayout;viewport:DocumentViewport;disabled?:boolean}>()
const emit=defineEmits<{(event:'group'):void;(event:'ungroup'):void;(event:'format'):void;(event:'remove'):void;(event:'arrange',value:'front'|'back'|'forward'|'backward'):void}>()
const {token}=theme.useToken(),style=computed(()=>{const first=props.objects[0];if(!first)return {};const offset=sceneOffset(props.layout,props.viewport),scale=props.viewport.zoom/100;return {left:`${Math.max(8,Math.min(props.viewport.width-340,offset.x+first.x*scale))}px`,top:`${Math.max(6,offset.y+first.y*scale-38)}px`,background:token.value.colorBgElevated,borderColor:token.value.colorBorderSecondary}})
</script>
<template><div v-if="objects.length" class="document-drawing-toolbar" :style="style" role="toolbar" aria-label="绘图组合工具栏" @pointerdown.stop><Space :size="2" wrap><Button v-if="objects.length>1" size="small" :disabled="disabled" @click="emit('group')">组合</Button><Button v-if="objects.every(object=>object.ref.kind==='group')" size="small" :disabled="disabled" @click="emit('ungroup')">取消组合</Button><Button v-if="objects.length===1&&objects[0]?.ref.kind==='chart'" size="small" :disabled="disabled" @click="emit('format')">编辑图表</Button><Tooltip v-for="item in [{value:'forward',label:'前移一层'},{value:'backward',label:'后移一层'},{value:'front',label:'置于顶层'},{value:'back',label:'置于底层'}] as const" :key="item.value" :title="item.label"><Button size="small" :disabled="disabled" @click="emit('arrange',item.value)">{{item.label}}</Button></Tooltip><Button size="small" danger :disabled="disabled" @click="emit('remove')">删除</Button></Space></div></template>
<style scoped>.document-drawing-toolbar{position:absolute;z-index:6;border:1px solid;padding:3px;border-radius:6px;max-width:calc(100% - 16px)}</style>
