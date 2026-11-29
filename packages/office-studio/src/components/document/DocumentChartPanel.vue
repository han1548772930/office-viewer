<script setup lang="ts">
import {ref,watch} from 'vue'
import {Alert,Button,Checkbox,Drawer,Form,FormItem,Input,InputNumber,Select,Space,Tabs} from 'antdv-next'
import type {DocumentDrawingChartDTO} from '../../domain/document-charts'
import {CHART_TYPE_CATALOG} from '../../features/charts/chart-catalog'
import DocumentShapePlacementControl from './DocumentShapePlacementControl.vue'
const props=defineProps<{open:boolean;chart?:DocumentDrawingChartDTO;disabled?:boolean;error?:string;inserting?:boolean}>()
const emit=defineEmits<{(event:'apply',chart:DocumentDrawingChartDTO):void;(event:'remove'):void;(event:'close'):void;(event:'closed'):void}>()
const draft=ref<DocumentDrawingChartDTO>(),data=ref(''),options=ref(''),error=ref(''),composing=ref(false)
watch(()=>[props.open,props.chart],()=>{if(props.chart&&props.open){draft.value=JSON.parse(JSON.stringify(props.chart));data.value=JSON.stringify(props.chart.data,null,2);options.value=JSON.stringify(props.chart.options??{},null,2);error.value=''}},{immediate:true})
function submit(){if(!draft.value||props.disabled||composing.value)return;try{emit('apply',{...draft.value,data:JSON.parse(data.value),options:JSON.parse(options.value)});error.value=''}catch(reason){error.value=reason instanceof Error?reason.message:String(reason)}}
</script>
<template>
  <Drawer :open="open" :title="inserting?'插入图表':'编辑图表'" :width="440" :mask="false" :keyboard="!composing" :after-open-change="shown=>{if(!shown)emit('closed')}" @close="()=>{if(!composing)emit('close')}">
    <Alert v-if="error||props.error" :message="error||props.error" type="error" show-icon />
    <Form v-if="draft" layout="vertical" :disabled="disabled" @finish="submit" @compositionstart="composing=true" @compositionend="composing=false">
      <Tabs :items="[{key:'chart',label:'图表'},{key:'data',label:'数据'},{key:'position',label:'位置'},{key:'options',label:'高级选项'}]">
        <template #contentRender="{item:tab}">
          <template v-if="tab.key==='chart'">
            <FormItem label="类型"><Select v-model:value="draft.type" show-search :options="CHART_TYPE_CATALOG.map(item=>({value:item.value,label:item.label}))" /></FormItem>
            <FormItem label="标题"><Input v-model:value="draft.title" /></FormItem><FormItem label="副标题"><Input v-model:value="draft.subtitle" /></FormItem>
            <FormItem label="分类字段"><Select v-model:value="draft.categoryField" :options="draft.data.fields.map((label,value)=>({label,value}))" /></FormItem>
            <FormItem label="数值字段"><Select v-model:value="draft.valueFields" mode="multiple" :options="draft.data.fields.map((label,value)=>({label,value}))" /></FormItem>
            <FormItem><Checkbox v-model:checked="draft.legend.visible">显示图例</Checkbox></FormItem><FormItem label="图例位置"><Select v-model:value="draft.legend.position" :options="[{value:'top',label:'上'},{value:'bottom',label:'下'},{value:'left',label:'左'},{value:'right',label:'右'}]" /></FormItem>
            <FormItem label="横轴标题"><Input v-model:value="draft.xAxis.title" /></FormItem><FormItem label="纵轴标题"><Input v-model:value="draft.yAxis.title" /></FormItem>
            <FormItem label="纵轴刻度"><Select v-model:value="draft.yAxis.scaleType" :options="[{value:'linear',label:'线性'},{value:'log',label:'对数'}]" /></FormItem>
            <FormItem label="名称"><Input v-model:value="draft.name" /></FormItem><FormItem label="替代文字"><Input.TextArea v-model:value="draft.description" :rows="2" /></FormItem>
          </template>
          <template v-else-if="tab.key==='data'"><FormItem label="字段及记录（JSON，保留数值、文本、布尔和空值）"><Input.TextArea v-model:value="data" :rows="16" spellcheck="false" /></FormItem></template>
          <template v-else-if="tab.key==='position'"><DocumentShapePlacementControl :placement="draft.placement" :disabled="disabled" @change="draft.placement=$event" /><FormItem label="宽度"><InputNumber v-model:value="draft.geometry.width" :min="1" :max="100000" /></FormItem><FormItem label="高度"><InputNumber v-model:value="draft.geometry.height" :min="1" :max="100000" /></FormItem></template>
          <template v-else><FormItem label="图表语义选项（JSON）"><Input.TextArea v-model:value="options" :rows="18" spellcheck="false" /></FormItem></template>
        </template>
      </Tabs>
      <Space><Button type="primary" html-type="submit" :disabled="composing">{{inserting?'插入':'应用'}}</Button><Button v-if="!inserting" danger :disabled="composing" @click="emit('remove')">删除图表</Button><Button :disabled="composing" @click="emit('close')">关闭</Button></Space>
    </Form>
  </Drawer>
</template>
