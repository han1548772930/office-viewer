<script setup lang="ts">
import { DocWrapStyle } from '../../domain/document-kinds'
import { Checkbox, FormItem, InputNumber, Select, Space } from 'antdv-next'
import type { DocumentShapePlacement, DocumentDrawingPosition } from '../../domain/document-shapes'
const props=defineProps<{placement:DocumentShapePlacement;disabled?:boolean}>()
const emit=defineEmits<{(event:'change',placement:DocumentShapePlacement):void}>()
const wrapping=[{value:'inline',label:'嵌入型'},{value:'wrapSquare',label:'四周型'},{value:'wrapTopAndBottom',label:'上下型'},{value:'behindText',label:'衬于文字下方'},{value:'inFrontOfText',label:'浮于文字上方'}]
const horizontal=['页面','栏','字符','页边距','内侧边距','外侧边距','左边距','右边距'],vertical=['页面','段落','行','页边距','上边距','下边距','内侧边距','外侧边距']
function change(patch:Partial<DocumentShapePlacement>){if(!props.disabled)emit('change',{...props.placement,...patch})}
function wrap(value:DocumentShapePlacement['wrappingStyle']){const {positionH,positionV,...placement}=props.placement;emit('change',{...placement,wrappingStyle:value,...(value==='inline'?{}:{positionH:positionH??{relativeFrom:0,posOffset:0},positionV:positionV??{relativeFrom:1,posOffset:0}})})}
function position(axis:'positionH'|'positionV',patch:Partial<DocumentDrawingPosition>){const previous=props.placement[axis]??{relativeFrom:axis==='positionH'?0:1,posOffset:0};change({[axis]:{...previous,...patch}})}
function mode(axis:'positionH'|'positionV',key:'posOffset'|'align'|'percent'){change({[axis]:{relativeFrom:props.placement[axis]?.relativeFrom??(axis==='positionH'?0:1),[key]:0}})}
</script>
<template>
  <FormItem label="文字环绕"><Select :disabled="disabled" :value="placement.wrappingStyle" :options="wrapping" @change="wrap" /></FormItem>
  <template v-if="placement.wrappingStyle!==DocWrapStyle.Inline">
    <template v-for="axis in ['positionH','positionV'] as const" :key="axis">
      <FormItem :label="axis==='positionH'?'水平基准':'垂直基准'"><Select :disabled="disabled" :value="placement[axis]?.relativeFrom??(axis==='positionH'?0:1)" :options="(axis==='positionH'?horizontal:vertical).map((label,value)=>({label,value}))" @change="value=>position(axis,{relativeFrom:value})" /></FormItem>
      <FormItem label="定位方式"><Select :disabled="disabled" :value="placement[axis]?.align!==undefined?'align':placement[axis]?.percent!==undefined?'percent':'posOffset'" :options="[{value:'posOffset',label:'偏移（像素）'},{value:'align',label:'对齐'},{value:'percent',label:'相对比例（%）'}]" @change="value=>mode(axis,value)" /></FormItem>
      <FormItem v-if="placement[axis]?.align!==undefined" label="对齐"><Select :disabled="disabled" :value="placement[axis]?.align" :options="(axis==='positionH'?['居中','内侧','左','外侧','右','两端','分散']:['下','中','内侧','外侧','上']).map((label,value)=>({label,value}))" @change="value=>position(axis,{align:value})" /></FormItem>
      <FormItem v-else :label="placement[axis]?.percent!==undefined?'比例':'偏移'"><InputNumber :disabled="disabled" :value="placement[axis]?.percent??placement[axis]?.posOffset??0" :min="-100000" :max="100000" @change="value=>{if(typeof value==='number')position(axis,{[placement[axis]?.percent!==undefined?'percent':'posOffset']:value})}" /></FormItem>
    </template>
    <FormItem label="环绕侧"><Select :disabled="disabled" :value="placement.wrapSide??'both'" :options="[{value:'both',label:'两侧'},{value:'left',label:'仅左侧'},{value:'right',label:'仅右侧'},{value:'largest',label:'较宽一侧'}]" @change="value=>change({wrapSide:value})" /></FormItem>
    <FormItem v-for="side in ['top','right','bottom','left'] as const" :key="side" :label="`文字距离 · ${{top:'上',right:'右',bottom:'下',left:'左'}[side]}`"><InputNumber :disabled="disabled" :value="placement.distances?.[side]??0" :min="0" :max="100000" @change="value=>{if(typeof value==='number')change({distances:{top:0,right:0,bottom:0,left:0,...placement.distances,[side]:value}})}" /></FormItem>
    <Space wrap><Checkbox :disabled="disabled" :checked="placement.allowOverlap!==false" @change="event=>change({allowOverlap:event.target.checked})">允许重叠</Checkbox><Checkbox :disabled="disabled" :checked="placement.layoutInCell!==false" @change="event=>change({layoutInCell:event.target.checked})">在表格单元格中布局</Checkbox><Checkbox :disabled="disabled" :checked="placement.lockAnchor" @change="event=>change({lockAnchor:event.target.checked})">锁定锚点</Checkbox></Space>
  </template>
</template>
