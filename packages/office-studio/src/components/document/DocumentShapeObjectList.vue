<script setup lang="ts">
import { DocHostKind, DocNoteKind } from '../../domain/document-kinds'
import { computed, ref } from 'vue'
import { Button, Checkbox, Drawer, Empty, Form, FormItem, Input, Select, Space, Tag , TextArea } from 'antdv-next'
import type { DocumentDrawingShapeDTO } from '../../domain/document-shapes'
import type { DocumentShapePatch } from '../../features/document/commands/document-shape-commands'
type DocumentShapeObjectPatch = Pick<DocumentShapePatch, 'name' | 'description' | 'visible' | 'selectable'>
const props=defineProps<{open:boolean;shapes:readonly DocumentDrawingShapeDTO[];selectedId?:string;editable:(id:string)=>boolean}>()
const emit=defineEmits<{(event:'close'):void;(event:'closed'):void;(event:'select',id:string):void;(event:'patch',id:string,patch:DocumentShapeObjectPatch):void;(event:'arrange',id:string,value:'forward'|'backward'):void}>()
const query=ref(''),filter=ref('all'),entries=computed(()=>[...props.shapes].reverse().filter(shape=>(filter.value==='all'||filter.value==='hidden'&&shape.visible===false||filter.value==='locked'&&shape.selectable===false)
  &&`${shape.name??''} ${shape.description??''} ${shape.id}`.toLowerCase().includes(query.value.toLowerCase())))
function hostLabel(shape:DocumentDrawingShapeDTO){const host=shape.placement.host;return !host?'正文':host.kind===DocHostKind.Story?`${host.sectionId} · ${({header:'页眉',footer:'页脚',firstPageHeader:'首页页眉',firstPageFooter:'首页页脚',evenPageHeader:'偶数页页眉',evenPageFooter:'偶数页页脚'})[host.story]}`:host.kind===DocHostKind.Note?`${host.noteKind===DocNoteKind.Footnote?'脚注':'尾注'} ${host.noteId}`:`${host.noteKind===DocNoteKind.Footnote?'脚注':'尾注'} · 分隔内容`}
</script>
<template>
  <Drawer :open="open" title="对象列表" :size="360" :mask="false" :after-open-change="shown=>{if(!shown)emit('closed')}" @close="emit('close')">
    <Form layout="vertical"><FormItem label="搜索对象"><Input v-model:value="query" allow-clear /></FormItem><FormItem label="筛选"><Select v-model:value="filter" :options="[{value:'all',label:'全部形状'},{value:'hidden',label:'隐藏形状'},{value:'locked',label:'不可选择形状'}]" /></FormItem></Form>
    <Empty v-if="!entries.length" description="没有匹配的形状" />
    <section v-for="shape in entries" :key="shape.id" class="doc-shape-object">
      <Tag>{{hostLabel(shape)}}</Tag><Button block :type="selectedId===shape.id?'primary':'default'" @click="emit('select',shape.id)">{{shape.name||shape.id}}</Button>
      <Form layout="vertical" :disabled="!editable(shape.id)"><FormItem label="名称"><Input :value="shape.name" @change="event=>emit('patch',shape.id,{name:event.target.value})" /></FormItem><FormItem label="替代文字"><TextArea :value="shape.description" :rows="2" @change="event=>emit('patch',shape.id,{description:event.target.value})" /></FormItem>
        <Space wrap><Checkbox :checked="shape.visible!==false" @change="event=>emit('patch',shape.id,{visible:event.target.checked})">可见</Checkbox><Checkbox :checked="shape.selectable!==false" @change="event=>emit('patch',shape.id,{selectable:event.target.checked})">可选择</Checkbox><Button @click="emit('arrange',shape.id,'forward')">前移</Button><Button @click="emit('arrange',shape.id,'backward')">后移</Button></Space>
      </Form>
    </section>
  </Drawer>
</template>
<style scoped>.doc-shape-object {padding-block:8px 16px}.doc-shape-object :deep(.ant-form-item){margin-block:8px}</style>
