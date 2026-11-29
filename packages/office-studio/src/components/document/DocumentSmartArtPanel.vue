<script setup lang="ts">
import { computed, ref, watch } from 'vue'
import { Button, Drawer, Form, FormItem, Input, Select, Space } from 'antdv-next'
import type { SheetSmartArtData } from '../../domain/sheet-shapes'
import type { SheetSmartArtOperation, SheetSmartArtPosition } from '../../features/sheet-shapes/sheet-smart-art'
import { documentId } from '../../features/document/model/document-model'
import { editSheetShapeText } from '../../features/sheet-shapes/sheet-shape-text-edit'
const props=defineProps<{open:boolean;data?:SheetSmartArtData;disabled?:boolean}>()
const emit=defineEmits<{(event:'operation',operation:SheetSmartArtOperation):void;(event:'convert'):void;(event:'close'):void;(event:'closed'):void}>()
const selected=ref<string>(),composing=ref(false),nodeText=ref(''),nodes=computed(()=>{const output:Array<{id:string;label:string;depth:number}>=[];const visit=(id:string,depth:number)=>{const node=props.data?.nodes[id];if(!node)return;output.push({id,label:`${'　'.repeat(depth)}${node.text.text||'空白节点'}`,depth});for(const child of node.childIds)visit(child,depth+1)};for(const id of props.data?.rootNodeIds??[])visit(id,0);return output}),node=computed(()=>selected.value?props.data?.nodes[selected.value]:undefined)
watch(()=>props.data,()=>{if(!selected.value||!props.data?.nodes[selected.value])selected.value=props.data?.rootNodeIds[0]})
watch(node,value=>{if(!composing.value)nodeText.value=value?.text.text??''})
function commitText(){if(node.value&&!composing.value&&nodeText.value!==node.value.text.text)emit('operation',{kind:'node',nodeId:node.value.id,update:{text:editSheetShapeText(node.value.text,nodeText.value)}})}
function insert(position:SheetSmartArtPosition){emit('operation',{kind:'insert',input:{node:{id:documentId('smartart-node'),role:position==='assistant'?'assistant':'node',childIds:[],text:{text:'文字'}},...(selected.value?{targetNodeId:selected.value}:{}),position}})}
function move(direction:-1|1){if(!node.value||!props.data)return;const list=node.value.parentId?props.data.nodes[node.value.parentId]!.childIds:props.data.rootNodeIds,target=list[list.indexOf(node.value.id)+direction];if(target)emit('operation',{kind:'move',input:{nodeId:node.value.id,targetNodeId:target,position:direction<0?'before':'after'}})}
</script>
<template>
  <Drawer :open="open" title="SmartArt" :width="380" :mask="false" :keyboard="!composing" :after-open-change="shown=>{if(!shown)emit('closed')}" @close="()=>{if(!composing)emit('close')}">
    <Form layout="vertical" :disabled="disabled">
      <FormItem label="节点"><Select v-model:value="selected" :disabled="composing" :options="nodes.map(node=>({value:node.id,label:node.label}))" /></FormItem>
      <FormItem v-if="node" label="节点文字"><Input.TextArea v-model:value="nodeText" :rows="5" @compositionstart="composing=true" @compositionend="()=>{composing=false;commitText()}" @change="commitText" /></FormItem>
      <Space wrap><Button @click="insert('after')">在后面添加</Button><Button @click="insert('below')">添加下级</Button><Button :disabled="!data?.layout.supportsAssistant" @click="insert('assistant')">添加助理</Button><Button :disabled="!node" @click="()=>{if(node)emit('operation',{kind:'delete',nodeId:node.id})}">删除节点</Button><Button :disabled="!node?.parentId" @click="()=>{if(node)emit('operation',{kind:'promote',nodeId:node.id})}">提升</Button><Button :disabled="!node" @click="()=>{if(node)emit('operation',{kind:'demote',nodeId:node.id})}">降低</Button><Button :disabled="!node" @click="move(-1)">上移</Button><Button :disabled="!node" @click="move(1)">下移</Button></Space>
      <FormItem label="方向"><Select :value="data?.direction??'ltr'" :options="[{value:'ltr',label:'从左向右'},{value:'rtl',label:'从右向左'}]" @change="direction=>emit('operation',{kind:'direction',direction})" /></FormItem>
      <FormItem label="布局类别"><Select :value="data?.layout.category" :options="[{value:'list',label:'列表'},{value:'process',label:'流程'},{value:'cycle',label:'循环'},{value:'hierarchy',label:'层次'},{value:'relationship',label:'关系'},{value:'matrix',label:'矩阵'},{value:'pyramid',label:'金字塔'},{value:'picture',label:'图片'},{value:'timeline',label:'时间线'},{value:'team',label:'组织'}]" @change="category=>emit('operation',{kind:'layout',id:category,category})" /></FormItem>
      <Space wrap><Button @click="emit('operation',{kind:'reset'})">重置图形</Button><Button @click="emit('convert')">转换为形状</Button></Space>
    </Form>
  </Drawer>
</template>
