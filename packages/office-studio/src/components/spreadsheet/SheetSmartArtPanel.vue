<script setup lang="ts">
import { computed, onScopeDispose, ref, watch } from 'vue'
import { Alert, Button, Checkbox, Drawer, Form, FormItem, Input, InputNumber, Select, Space, Tabs, Upload } from 'antdv-next'
import type { SheetSmartArtData } from '../../domain/sheet-shapes.ts'
import type { SheetSmartArtOperation, SheetSmartArtPosition } from '../../features/sheet-shapes/sheet-smart-art.ts'
import { SHEET_SMART_ART_CATALOG, SHEET_SMART_ART_CATEGORIES, SHEET_SMART_ART_GALLERY } from '../../features/sheet-shapes/sheet-smart-art-catalog.ts'
import { SHEET_SMART_ART_COLOR_STYLES, SHEET_SMART_ART_QUICK_STYLES } from '../../features/sheet-shapes/sheet-smart-art-styles.ts'
import { editSheetShapeText, patchSheetShapeText } from '../../features/sheet-shapes/sheet-shape-text-edit.ts'
import { prepareSheetImageFiles } from '../../features/sheet-images/sheet-image-io.ts'
import { drawingAffineFrame, drawingAffineWithFrame } from '../../domain/drawing-affine.ts'
import { sheetSmartArtFrameGeometry } from '../../features/sheet-shapes/sheet-smart-art-presentation.ts'
import { shapeWithAffineTransform } from '../../features/sheet-shapes/shape-affine-transform.ts'
import SheetShapeColor from './SheetShapeColor.vue'
import SheetSmartArtTextPane from './SheetSmartArtTextPane.vue'
import { sheetSmartArtNodeCapabilities } from '../../features/sheet-shapes/sheet-smart-art-capabilities.ts'
const props = defineProps<{ open: boolean; data?: SheetSmartArtData; disabled?: boolean; error?: string; userId?:string }>()
const emit = defineEmits<{ (event: 'operation', operation: SheetSmartArtOperation): void; (event: 'convert'): void; (event: 'close'): void; (event: 'closed'): void }>()
let imageTask: AbortController | undefined
const imageBusy = ref(false), localError = ref(''), selected = ref(''), presentationId = ref(''), composing = ref(false), category = ref('all'), node = computed(() => props.data?.nodes[selected.value]), presentation = computed(() => props.data?.presentationShapes[presentationId.value]),
  presentationFrame = computed(() => presentation.value ? drawingAffineFrame(sheetSmartArtFrameGeometry(presentation.value.geometry)) : undefined),
  presentationRotation=computed(()=>{const m=presentation.value&&sheetSmartArtFrameGeometry(presentation.value.geometry).matrix;return m?Math.atan2(m.b,m.a)*180/Math.PI:0}),
  nodes = computed(() => { const result: Array<{ value: string; label: string }> = []; const visit = (id: string, depth: number) => { const value = props.data?.nodes[id]; if (value) { result.push({ value: id, label: `${'　'.repeat(depth)}${value.role === 'assistant' ? '助理：' : ''}${value.text.text || '空白节点'}` }); value.childIds.forEach(child => visit(child, depth + 1)) } }; props.data?.rootNodeIds.forEach(id => visit(id, 0)); return result }),
  siblings = computed(() => node.value?.parentId ? props.data?.nodes[node.value.parentId]?.childIds ?? [] : props.data?.rootNodeIds ?? []), index = computed(() => siblings.value.indexOf(selected.value)),
  capabilities = computed(() => sheetSmartArtNodeCapabilities(props.data, selected.value)),
  layouts = computed(() => SHEET_SMART_ART_CATEGORIES.filter(row => category.value === 'all' || row.id === category.value).map(row => ({ label: row.name, options: SHEET_SMART_ART_GALLERY.filter(item => item.category === row.id).map(item => ({ value: item.galleryId, label: SHEET_SMART_ART_CATALOG.find(row => row.id === item.id)!.name, id: item.id, category: row.id })) }))),
  layoutValue = computed(() => SHEET_SMART_ART_GALLERY.find(item => item.id === props.data?.layout.id && (category.value === 'all' || item.category === category.value))?.galleryId),
  quickNames: Record<string, string> = { flat:'简单填充',outline:'轮廓',subtle:'细微效果',moderate:'适度效果',intense:'强烈效果',bevel:'棱台',inset:'凹陷',cartoon:'卡通',powder:'粉末',brick:'砖块',flatScene:'平面场景',metal:'金属',sunset:'日落',birdEye:'鸟瞰' }
watch(() => [props.open, props.data] as const, () => {
  imageTask?.abort(); imageTask = undefined; imageBusy.value = false; localError.value = ''
  if (!props.open) composing.value = false
  if (!props.data?.nodes[selected.value]) selected.value = props.data?.rootNodeIds[0] ?? ''
  if (!props.data?.presentationShapes[presentationId.value]) presentationId.value = props.data?.presentationOrder[0] ?? ''
  if (composing.value) composing.value = false
}, { immediate: true })
function operation(value: SheetSmartArtOperation) { if (!props.disabled && !composing.value) emit('operation', value) }
function insert(position: SheetSmartArtPosition) { operation({ kind: 'insert', input: { node: { id: crypto.randomUUID(), childIds: [], role: position === 'assistant' ? 'assistant' : 'node', text: { text: '文字' } }, ...(node.value ? { targetNodeId: node.value.id } : {}), position } }) }
function move(offset: number) { const targetNodeId = siblings.value[index.value + offset]; if (node.value && targetNodeId) operation({ kind: 'move', input: { nodeId: node.value.id, targetNodeId, position: offset < 0 ? 'before' : 'after' } }) }
function fontSize(value: number | string | null) { if (node.value && typeof value === 'number') operation({ kind: 'node', nodeId: node.value.id, update: { text: patchSheetShapeText(node.value.text, { fontSize: value },props.userId), fontSizeMode: 'manual' } }) }
function geometry(field: 'left' | 'top' | 'width' | 'height' | 'rotation', value: number | string | null) {
  const shape = presentation.value; if (!shape || typeof value !== 'number') return
  const before = sheetSmartArtFrameGeometry(shape.geometry), projected = field === 'rotation' ? shapeWithAffineTransform({ id: shape.id, source: { kind: 'preset', preset: 'none' }, geometry: before }, { rotation: value }).geometry : drawingAffineWithFrame(before, { ...drawingAffineFrame(before), [field]: value }), frame = drawingAffineFrame(projected)
  operation({ kind: 'presentation', id: shape.id, update: { geometry: { ...frame, width: projected.width, height: projected.height, matrix: projected.matrix, rotation: Math.atan2(projected.matrix.b, projected.matrix.a) * 180 / Math.PI } } })
}
function presentText(value: unknown) { const shape = presentation.value; if (shape && !composing.value && typeof value === 'string') operation({ kind: 'presentationText', id: shape.id, text: editSheetShapeText(shape.data.text ?? { text: '' }, value,props.userId) }) }
function finishPresentationComposition(event: CompositionEvent) {
  composing.value = false
  if (event.target instanceof HTMLTextAreaElement) presentText(event.target.value)
}
function presentColor(color: string | number) { const shape = presentation.value; if (shape) operation({ kind: 'presentation', id: shape.id, update: { data: { ...shape.data, fill: { kind: 'solid', color: String(color) } } } }) }
function crop(field: 'left' | 'right' | 'top' | 'bottom', value: number | string | null) { const shape = presentation.value, picture = shape?.data.fill?.picture; if (shape && picture && typeof value === 'number') operation({ kind: 'presentation', id: shape.id, update: { data: { ...shape.data, fill: { ...shape.data.fill!, picture: { ...picture, crop: { left:0,top:0,right:0,bottom:0,...picture.crop,[field]:value / 100 } } } } } }) }
function picture(file: File) {
  const shape = presentation.value, snapshot = JSON.stringify(props.data); if (!shape || props.disabled) return false
  imageTask?.abort(); const task = imageTask = new AbortController(); imageBusy.value = true
  void prepareSheetImageFiles([file], { signal: task.signal }).then(resources => { if (imageTask === task && !task.signal.aborted && props.open && presentation.value?.id === shape.id && JSON.stringify(props.data) === snapshot) operation({ kind: 'presentationImage', id: shape.id, resource: resources[0]! }) }).catch(reason => { if (!task.signal.aborted) localError.value = reason instanceof Error ? reason.message : '无法读取SmartArt图片。' }).finally(() => { if (imageTask === task) { imageTask = undefined; imageBusy.value = false } })
  return false
}
onScopeDispose(() => imageTask?.abort())
</script>
<template>
  <Drawer :open="open" title="SmartArt" :size="420" :mask="false" :keyboard="!composing" :after-open-change="shown=>{if(!shown)emit('closed')}" @close="()=>{if(!composing)emit('close')}">
    <Alert v-if="error||localError" type="error" :message="error||localError" show-icon />
    <Form layout="vertical" :disabled="disabled||imageBusy">
      <Tabs :items="[{key:'graphic',label:'创建图形'},{key:'layout',label:'布局'},{key:'style',label:'样式'},{key:'shape',label:'呈现对象'}]">
        <template #contentRender="{item:tab}">
          <template v-if="tab.key==='graphic'">
            <FormItem label="节点"><Select v-model:value="selected" :disabled="composing" :options="nodes" /></FormItem>
            <FormItem label="文字窗格"><SheetSmartArtTextPane v-if="data" :data="data" :user-id="userId" :disabled="disabled||imageBusy" :selected="selected" @operation="operation" @select="selected=$event" @composing="composing=$event" /></FormItem>
            <Space wrap><Button :disabled="!capabilities.canAddAfter" @click="insert('before')">在前面添加</Button><Button :disabled="!capabilities.canAddAfter" @click="insert('after')">在后面添加</Button><Button :disabled="!capabilities.canAddAbove" @click="insert('above')">添加上级</Button><Button :disabled="!capabilities.canAddBelow" @click="insert('below')">添加下级</Button><Button :disabled="!capabilities.canAddAssistant" @click="insert('assistant')">添加助理</Button><Button :disabled="!capabilities.canDelete" @click="()=>{if(node)operation({kind:'delete',nodeId:node.id})}">删除</Button><Button :disabled="!capabilities.canPromote" @click="()=>{if(node)operation({kind:'promote',nodeId:node.id})}">提升</Button><Button :disabled="!capabilities.canDemote" @click="()=>{if(node)operation({kind:'demote',nodeId:node.id})}">降低</Button><Button :disabled="!capabilities.canMoveUp" @click="move(-1)">上移</Button><Button :disabled="!capabilities.canMoveDown" @click="move(1)">下移</Button></Space>
            <FormItem label="文字大小"><InputNumber :value="node?.text.fontSize??14" :min="1" :max="400" :disabled="!node" @change="fontSize" /></FormItem>
            <FormItem><Checkbox :checked="node?.fontSizeMode!=='manual'" :disabled="!node" @change="event=>{if(node)operation({kind:'node',nodeId:node.id,update:{fontSizeMode:event.target.checked?'automatic':'manual'}})}">自动调整字号</Checkbox></FormItem>
            <FormItem label="方向"><Select :value="data?.direction??'ltr'" :options="[{value:'ltr',label:'从左向右'},{value:'rtl',label:'从右向左'}]" @change="direction=>operation({kind:'direction',direction})" /></FormItem>
          </template>
          <template v-else-if="tab.key==='layout'">
            <FormItem label="类别"><Select v-model:value="category" :options="[{value:'all',label:'全部'},...SHEET_SMART_ART_CATEGORIES.map(row=>({value:row.id,label:row.name}))]" /></FormItem>
            <FormItem label="布局"><Select :value="layoutValue" show-search option-filter-prop="label" :options="layouts" @change="value=>{const item=SHEET_SMART_ART_GALLERY.find(row=>row.galleryId===value);if(item)operation({kind:'layout',id:item.id,category:item.category})}" /></FormItem>
          </template>
          <template v-else-if="tab.key==='style'">
            <FormItem label="快速样式"><Select :value="data?.quickStyleId" :options="SHEET_SMART_ART_QUICK_STYLES.map(row=>({value:row.id,label:quickNames[row.preview]}))" @change="id=>operation({kind:'quickStyle',id})" /></FormItem>
            <FormItem label="颜色"><Select :value="data?.colorStyleId" :options="SHEET_SMART_ART_COLOR_STYLES.map(row=>({value:row.id,label:`${row.section} · ${row.key}`}))" @change="id=>operation({kind:'colorStyle',id})" /></FormItem>
            <Button @click="operation({kind:'reset'})">重置图形</Button>
          </template>
          <template v-else>
            <FormItem label="呈现对象"><Select v-model:value="presentationId" :options="(data?.presentationOrder??[]).map(id=>({value:id,label:`${data?.presentationShapes[id]?.name??id} · ${data?.presentationShapes[id]?.role}`}))" /></FormItem>
            <FormItem v-for="field in ['left','top','width','height','rotation'] as const" :key="field" :label="({left:'水平位置',top:'垂直位置',width:'宽度',height:'高度',rotation:'旋转'})[field]"><InputNumber :value="field==='rotation'?presentationRotation:(presentationFrame?.[field]??0)" :min="field==='width'||field==='height' ? .001 : -100000" :max="100000" @change="value=>geometry(field,value)" /></FormItem>
            <FormItem v-if="presentation?.data.text" label="呈现文字"><Input.TextArea :value="presentation.data.text.text" :rows="3" @compositionstart="composing=true" @compositionend="finishPresentationComposition" @update:value="presentText" /></FormItem>
            <FormItem v-if="presentation&&presentation.role!=='image'" label="填充"><SheetShapeColor :color="presentation.data.fill?.color" @select="presentColor" /></FormItem>
            <template v-if="presentation?.role==='image'"><FormItem label="图片"><Upload accept="image/png,image/jpeg,image/gif,image/webp,image/bmp" :show-upload-list="false" :before-upload="picture"><Button :loading="imageBusy">选择或替换图片</Button></Upload></FormItem><FormItem v-for="field in ['left','top','right','bottom'] as const" :key="field" :label="`裁剪 ${field}`"><InputNumber :value="(presentation.data.fill?.picture?.crop?.[field]??0)*100" :min="-100" :max="99" :disabled="!presentation.data.fill?.picture" @change="value=>crop(field,value)" /></FormItem></template>
          </template>
        </template>
      </Tabs>
      <Button @click="()=>{if(!disabled&&!composing)emit('convert')}">转换为形状</Button>
    </Form>
  </Drawer>
</template>
