<script setup lang="ts">
import { computed, useId } from 'vue'
import { Alert, Button, Checkbox, Collapse, Drawer, Form, FormItem, Input, InputNumber, Select, Slider, Space, Tabs, Upload, theme } from 'antdv-next'
import type { ShapeRenderInput, SheetShapeData, SheetShapeFill, SheetShapePlacement, SheetShapeStroke, SheetShapeText } from '../../domain/sheet-shapes.ts'
import type { SheetShapePatch } from '../../features/sheet-shapes/sheet-shape-authoring.ts'
import { drawingAffineFrame, drawingAffineWithFrame } from '../../domain/drawing-affine.ts'
import SheetShapeColor from './SheetShapeColor.vue'
import SheetShapeTextWarpFields from './SheetShapeTextWarpFields.vue'
const props = withDefaults(defineProps<{ open: boolean; shape?: ShapeRenderInput & { placement?: SheetShapePlacement }; showPlacement?: boolean; paintOnly?: boolean; disabled?: boolean; error?: string; busy?: boolean }>(), { showPlacement: true })
const panelId = useId()
const fieldId = (field: string) => `${panelId}-${field}`
const emit = defineEmits<{ (event: 'patch', patch: SheetShapePatch): void; (event: 'text-patch', patch: Partial<SheetShapeText>): void; (event: 'placement-kind', kind: SheetShapePlacement['kind']): void; (event: 'close'): void; (event: 'closed'): void; (event: 'picture', files: readonly File[]): void; (event: 'rotate', angle: number): void; (event: 'text'): void; (event: 'smart-art'): void }>()
const { token } = theme.useToken(), data = computed<SheetShapeData>(() => props.shape?.shapeData ?? { version: 1 }),
  fill = computed<SheetShapeFill>(() => data.value.fill ?? { kind: 'solid', color: '#156082' }),
  stroke = computed<SheetShapeStroke>(() => data.value.stroke ?? { fill: { kind: 'solid', color: '#000000' }, width: 1 }),
  text = computed<SheetShapeText>(() => data.value.text ?? { text: '' }), frame = computed(() => props.shape && drawingAffineFrame(props.shape.geometry)),
  rotation = computed(() => props.shape ? Math.atan2(props.shape.geometry.matrix.b, props.shape.geometry.matrix.a) * 180 / Math.PI : 0)
const options = <T extends string>(entries: readonly T[]) => entries.map(value => ({ label: value, value }))
const dashOptions = [{ value: 'solid', label: '实线' }, { value: 'roundDot', label: '圆点' }, { value: 'squareDot', label: '方点' }, { value: 'dash', label: '短划线' }, { value: 'dashDot', label: '划点线' }, { value: 'longDash', label: '长划线' }, { value: 'longDashDot', label: '长划点线' }, { value: 'longDashDotDot', label: '长划双点线' }]
function update(patch: Partial<SheetShapeData>) { if (!props.disabled && props.shape) emit('patch', { shapeData: { ...data.value, ...patch } }) }
function updateFill(patch: Partial<SheetShapeFill>) { update({ fill: { ...fill.value, ...patch } }) }
function fillKind(kind: SheetShapeFill['kind']) {
  if (kind === 'gradient') updateFill({ kind, gradient: fill.value.gradient ?? { kind: 'linear', angle: 0, stops: [{ position: 0, color: '#156082' }, { position: 1, color: '#FFFFFF' }] } })
  else if (kind === 'pattern') updateFill({ kind, pattern: fill.value.pattern ?? { preset: 'pct50', foreground: '#156082', background: '#FFFFFF' } })
  else if (kind === 'picture') { if (fill.value.picture) updateFill({ kind }); else return }
  else updateFill({ kind, ...(kind === 'solid' ? { color: fill.value.color ?? '#156082' } : {}) })
}
function updateStroke(patch: Partial<SheetShapeStroke>) { update({ stroke: { ...stroke.value, ...patch } }) }
function updateText(patch: Partial<SheetShapeText>) { if (!props.disabled && props.shape) emit('text-patch', patch) }
function geometry(field: 'left' | 'top' | 'width' | 'height', value: number | string | null) { if (props.shape && frame.value && typeof value === 'number') emit('patch', { geometry: drawingAffineWithFrame(props.shape.geometry, { ...frame.value, [field]: value }) }) }
function stop(index: number, patch: Partial<NonNullable<SheetShapeFill['gradient']>['stops'][number]>) { const gradient = fill.value.gradient!; updateFill({ gradient: { ...gradient, stops: gradient.stops.map((stop, position) => position === index ? { ...stop, ...patch } : stop) } }) }
function picture(file: File) { emit('picture', [file]); return false }
function shadow(enabled: boolean) { const effects = { ...data.value.effects }; if (enabled) effects.shadow = effects.shadow ?? { color: '#000000', opacity: .35, blur: 4, distance: 4, angle: 45 }; else delete effects.shadow; update({ effects }) }
</script>
<template>
  <Drawer :open="open" :title="paintOnly ? '设置文字绘图格式' : '设置形状格式'" :size="370" :mask="false" :after-open-change="(shown: boolean) => { if (!shown) emit('closed') }" @close="emit('close')">
    <Alert v-if="error" type="error" :message="error" show-icon class="shape-error" />
    <Form v-if="shape" layout="vertical" :disabled="disabled || busy" class="shape-format-form">
      <Button v-if="data.smartArt && !paintOnly" block @click="emit('smart-art')">编辑 SmartArt</Button>
      <Tabs :items="paintOnly ? [{ key: 'style', label: '绘图选项' }] : [{ key: 'style', label: '形状选项' }, { key: 'text', label: '文字选项' }, { key: 'position', label: '大小与属性' }]">
        <template #contentRender="{ item: tab }">
        <template v-if="tab.key === 'style'">
          <Collapse :default-active-key="['fill', 'line']" :items="[{ key: 'fill', label: '填充' }, { key: 'line', label: '线条' }, { key: 'effects', label: '效果' }]">
            <template #contentRender="{ item: section }">
            <template v-if="section.key === 'fill'">
              <FormItem label="填充类型" :html-for="fieldId('field-1')"><Select :id="fieldId('field-1')" :value="fill.kind" :options="[{value:'none',label:'无填充'},{value:'solid',label:'纯色填充'},{value:'gradient',label:'渐变填充'},{value:'pattern',label:'图案填充'},{value:'picture',label:'图片填充'}]" @change="fillKind" /></FormItem>
              <FormItem v-if="fill.kind === 'solid'" label="颜色"><SheetShapeColor :color="fill.color" :selected-color="fill.color" @select="updateFill({ color: String($event) })" /></FormItem>
              <FormItem v-if="fill.kind !== 'none'" label="透明度" :html-for="fieldId('field-2')"><Slider :id="fieldId('field-2')" :value="Math.round((1 - (fill.opacity ?? 1)) * 100)" :min="0" :max="100" @change-complete="(value: number) => updateFill({ opacity: 1 - value / 100 })" /></FormItem>
              <template v-if="fill.kind === 'gradient' && fill.gradient">
                <FormItem label="类型" :html-for="fieldId('field-3')"><Select :id="fieldId('field-3')" :value="fill.gradient.kind" :options="[{value:'linear',label:'线性'},{value:'radial',label:'径向'},{value:'angular',label:'角度'},{value:'diamond',label:'菱形'}]" @change="value => updateFill({ gradient: { ...fill.gradient!, kind: value } })" /></FormItem>
                <FormItem label="角度" :html-for="fieldId('field-4')"><InputNumber :id="fieldId('field-4')" :value="fill.gradient.angle ?? 0" :min="-360" :max="360" @change="value => { if (typeof value === 'number') updateFill({ gradient: { ...fill.gradient!, angle: value } }) }" /></FormItem>
                <div v-for="(item, index) in fill.gradient.stops" :key="index" class="shape-stop">
                  <FormItem :label="`色标 ${index + 1}`"><SheetShapeColor :color="item.color" :selected-color="item.color" @select="stop(index, { color: String($event) })" /></FormItem>
                  <FormItem label="位置" :html-for="fieldId('field-5' + '-' + index)"><InputNumber :id="fieldId('field-5' + '-' + index)" :value="Math.round(item.position * 100)" :min="0" :max="100" @change="value => { if (typeof value === 'number') stop(index, { position: value / 100 }) }" /></FormItem>
                  <Button :disabled="fill.gradient.stops.length <= 2" @click="updateFill({ gradient: { ...fill.gradient!, stops: fill.gradient!.stops.filter((_, position) => position !== index) } })">删除</Button>
                </div>
                <Button @click="updateFill({ gradient: { ...fill.gradient!, stops: [...fill.gradient!.stops, { position: .5, color: '#FFFFFF' }] } })">添加色标</Button>
              </template>
              <template v-if="fill.kind === 'pattern' && fill.pattern">
                <FormItem label="图案" :html-for="fieldId('field-6')"><Select :id="fieldId('field-6')" :value="fill.pattern.preset" :options="options(['pct5','pct10','pct20','pct25','pct30','pct40','pct50','pct60','pct70','pct75','pct80','pct90','horz','vert','cross','dnDiag','upDiag','diagCross','smGrid','lgGrid','dotGrid','horzBrick','diagBrick','weave','plaid','wave','zigZag'])" @change="value => updateFill({ pattern: { ...fill.pattern!, preset: value } })" /></FormItem>
                <FormItem label="前景色"><SheetShapeColor :color="fill.pattern.foreground" @select="value => updateFill({ pattern: { ...fill.pattern!, foreground: String(value) } })" /></FormItem>
                <FormItem label="背景色"><SheetShapeColor :color="fill.pattern.background" @select="value => updateFill({ pattern: { ...fill.pattern!, background: String(value) } })" /></FormItem>
              </template>
              <FormItem label="图片"><Upload accept="image/png,image/jpeg,image/gif,image/webp,image/bmp" :show-upload-list="false" :before-upload="picture"><Button :loading="busy">选择或替换图片</Button></Upload></FormItem>
              <template v-if="fill.kind === 'picture' && fill.picture">
                <FormItem label="填充方式" :html-for="fieldId('field-7')"><Select :id="fieldId('field-7')" :value="fill.picture.mode" :options="[{value:'stretch',label:'拉伸'},{value:'tile',label:'平铺'}]" @change="mode => updateFill({ picture: { ...fill.picture!, mode } })" /></FormItem>
                <FormItem><Checkbox :checked="fill.picture.rotateWithShape !== false" @change="event => updateFill({ picture: { ...fill.picture!, rotateWithShape: event.target.checked } })">随形状旋转</Checkbox></FormItem>
                <FormItem v-for="field in ['left','top','right','bottom'] as const" :key="field" :label="`裁剪 ${field}`" :html-for="fieldId('field-8' + '-' + field)"><InputNumber :id="fieldId('field-8' + '-' + field)" :value="(fill.picture.crop?.[field] ?? 0) * 100" :min="-100" :max="99" @change="value => { if (typeof value === 'number') updateFill({ picture: { ...fill.picture!, crop: { left:0,top:0,right:0,bottom:0,...fill.picture!.crop,[field]: value / 100 } } }) }" /></FormItem>
              </template>
            </template>
            <template v-else-if="section.key === 'line'">
              <FormItem label="线条"><Checkbox :checked="stroke.fill.kind !== 'none'" @change="event => updateStroke({ fill: event.target.checked ? { kind: 'solid', color: '#000000' } : { kind: 'none' } })">显示轮廓</Checkbox></FormItem>
              <FormItem label="颜色"><SheetShapeColor :color="stroke.fill.color" @select="value => updateStroke({ fill: { kind: 'solid', color: String(value), ...(stroke.fill.opacity === undefined ? {} : { opacity: stroke.fill.opacity }) } })" /></FormItem>
              <FormItem label="宽度" :html-for="fieldId('field-9')"><InputNumber :id="fieldId('field-9')" :value="stroke.width" :min="0" :max="100" :step=".25" @change="value => { if (typeof value === 'number') updateStroke({ width: value }) }" /></FormItem>
              <FormItem label="透明度" :html-for="fieldId('field-10')"><Slider :id="fieldId('field-10')" :value="Math.round((1 - (stroke.fill.opacity ?? 1)) * 100)" @change-complete="(value: number) => updateStroke({ fill: { ...stroke.fill, opacity: 1 - value / 100 } })" /></FormItem>
              <FormItem label="虚线" :html-for="fieldId('field-11')"><Select :id="fieldId('field-11')" :value="stroke.dash ?? 'solid'" :options="dashOptions" @change="dash => updateStroke({ dash })" /></FormItem>
              <FormItem label="端点" :html-for="fieldId('field-12')"><Select :id="fieldId('field-12')" :value="stroke.cap ?? 'flat'" :options="[{value:'flat',label:'平'},{value:'round',label:'圆'},{value:'square',label:'方'}]" @change="cap => updateStroke({ cap })" /></FormItem>
              <FormItem label="联接" :html-for="fieldId('field-13')"><Select :id="fieldId('field-13')" :value="stroke.join ?? 'miter'" :options="[{value:'miter',label:'斜接'},{value:'round',label:'圆角'},{value:'bevel',label:'棱角'}]" @change="join => updateStroke({ join })" /></FormItem>
              <FormItem v-if="!paintOnly" label="手绘" :html-for="fieldId('field-14')"><Select :id="fieldId('field-14')" :value="data.sketch ?? 'none'" :options="[{value:'none',label:'无'},{value:'curved',label:'曲线'},{value:'freehand',label:'自由手绘'},{value:'handDrawn',label:'手绘'}]" @change="sketch => update({ sketch })" /></FormItem>
              <template v-for="field in paintOnly ? [] : ['startArrow','endArrow'] as const" :key="field">
                <FormItem :label="field === 'startArrow' ? '开始箭头' : '结束箭头'" :html-for="fieldId('field-15' + '-' + field)"><Select :id="fieldId('field-15' + '-' + field)" :value="stroke[field]?.kind ?? 'none'" :options="[{value:'none',label:'无'},{value:'triangle',label:'三角'},{value:'open',label:'开放'},{value:'diamond',label:'菱形'},{value:'stealth',label:'燕尾'},{value:'oval',label:'椭圆'}]" @change="kind => updateStroke({ [field]: { ...stroke[field], kind } })" /></FormItem>
                <FormItem label="箭头大小" :html-for="fieldId('field-16' + '-' + field)"><Select :id="fieldId('field-16' + '-' + field)" :value="stroke[field]?.length ?? 'medium'" :options="[{value:'small',label:'小'},{value:'medium',label:'中'},{value:'large',label:'大'}]" @change="size => updateStroke({ [field]: { kind: stroke[field]?.kind ?? 'none', width: size, length: size } })" /></FormItem>
              </template>
            </template>
            <template v-else-if="section.key === 'effects'">
              <FormItem><Checkbox :checked="Boolean(data.effects?.shadow)" @change="event => shadow(event.target.checked)">阴影</Checkbox></FormItem>
              <template v-if="data.effects?.shadow">
                <FormItem label="阴影颜色"><SheetShapeColor :color="data.effects.shadow.color" @select="value => update({ effects: { ...data.effects, shadow: { ...data.effects!.shadow!, color: String(value) } } })" /></FormItem>
                <FormItem v-for="field in ['blur','distance','angle'] as const" :key="field" :label="({blur:'模糊',distance:'距离',angle:'角度'})[field]" :html-for="fieldId('field-17' + '-' + field)"><InputNumber :id="fieldId('field-17' + '-' + field)" :value="data.effects.shadow[field]" :min="field === 'angle' ? -360 : 0" :max="field === 'angle' ? 360 : 100" @change="value => { if (typeof value === 'number') update({ effects: { ...data.effects, shadow: { ...data.effects!.shadow!, [field]: value } } }) }" /></FormItem>
              </template>
              <FormItem label="柔化边缘" :html-for="fieldId('field-18')"><InputNumber :id="fieldId('field-18')" :value="data.effects?.softEdge ?? 0" :min="0" :max="100" @change="value => { if (typeof value === 'number') update({ effects: { ...data.effects, softEdge: value } }) }" /></FormItem>
            </template>
            </template>
          </Collapse>
        </template>
        <template v-else-if="tab.key === 'text'">
          <Button block @click="emit('text')">编辑文字</Button>
          <FormItem label="字体" :html-for="fieldId('field-19')"><Input :id="fieldId('field-19')" :value="text.fontFamily ?? 'Arial'" @change="event => updateText({ fontFamily: event.target.value })" /></FormItem>
          <FormItem label="字号" :html-for="fieldId('field-20')"><InputNumber :id="fieldId('field-20')" :value="text.fontSize ?? 14" :min="1" :max="400" @change="value => { if (typeof value === 'number') updateText({ fontSize: value }) }" /></FormItem>
          <FormItem label="文字颜色"><SheetShapeColor :color="text.color" @select="value => updateText({ color: String(value) })" /></FormItem>
          <Space wrap><Checkbox v-for="field in ['bold','italic','underline','strike'] as const" :key="field" :checked="text[field]" @change="event => updateText({ [field]: event.target.checked })">{{ ({bold:'加粗',italic:'斜体',underline:'下划线',strike:'删除线'})[field] }}</Checkbox></Space>
          <FormItem label="水平对齐" :html-for="fieldId('field-21')"><Select :id="fieldId('field-21')" :value="text.align ?? 'left'" :options="[{value:'left',label:'左对齐'},{value:'center',label:'居中'},{value:'right',label:'右对齐'},{value:'justify',label:'两端对齐'},{value:'distributed',label:'分散对齐'}]" @change="align => updateText({ align })" /></FormItem>
          <FormItem label="垂直对齐" :html-for="fieldId('field-22')"><Select :id="fieldId('field-22')" :value="text.verticalAlign ?? 'top'" :options="[{value:'top',label:'顶端'},{value:'middle',label:'居中'},{value:'bottom',label:'底端'}]" @change="verticalAlign => updateText({ verticalAlign })" /></FormItem>
          <FormItem label="文字方向" :html-for="fieldId('field-23')"><Select :id="fieldId('field-23')" :value="text.direction ?? 'horizontal'" :options="[{value:'horizontal',label:'横排'},{value:'vertical',label:'竖排90°'},{value:'vertical270',label:'竖排270°'},{value:'eastAsianVertical',label:'东亚竖排'},{value:'stacked',label:'堆叠'},{value:'mongolianVertical',label:'蒙古文竖排'},{value:'wordArtVerticalRtl',label:'从右向左艺术字'}]" @change="direction => updateText({ direction })" /></FormItem>
          <FormItem label="自动调整" :html-for="fieldId('field-24')"><Select :id="fieldId('field-24')" :value="text.autoFit ?? 'none'" :options="[{value:'none',label:'不自动调整'},{value:'shrink',label:'溢出时缩小文字'},{value:'resize',label:'根据文字调整形状'}]" @change="autoFit => updateText({ autoFit })" /></FormItem>
          <SheetShapeTextWarpFields :value="text.warp" :disabled="disabled || busy" :name-prefix="['text', 'warp']" @update:value="warp => updateText({ warp })" />
          <FormItem><Checkbox :checked="text.wrap !== false" @change="event => updateText({ wrap: event.target.checked })">形状中的文字自动换行</Checkbox></FormItem>
          <FormItem v-for="field in ['left','top','right','bottom'] as const" :key="field" :label="`内边距 ${field}`" :html-for="fieldId('field-25' + '-' + field)"><InputNumber :id="fieldId('field-25' + '-' + field)" :value="text.padding?.[field] ?? 4" :min="0" :max="1000" @change="value => { if (typeof value === 'number') updateText({ padding: {left:4,top:4,right:4,bottom:4,...text.padding,[field]:value} }) }" /></FormItem>
        </template>
        <template v-else-if="tab.key === 'position'">
          <FormItem label="名称" :html-for="fieldId('field-26')"><Input :id="fieldId('field-26')" :value="shape.name" @change="event => emit('patch', { name: event.target.value })" /></FormItem>
          <FormItem label="替代文字" :html-for="fieldId('field-27')"><Input.TextArea :id="fieldId('field-27')" :value="shape.description" :rows="3" @change="event => emit('patch', { description: event.target.value })" /></FormItem>
          <FormItem v-for="field in ['left','top','width','height'] as const" :key="field" :label="({left:'水平位置',top:'垂直位置',width:'宽度',height:'高度'})[field]" :html-for="fieldId('field-28' + '-' + field)"><InputNumber :id="fieldId('field-28' + '-' + field)" :value="frame?.[field]" :min="field === 'width' || field === 'height' ? .01 : -100000" :max="100000" @change="value => geometry(field, value)" /></FormItem>
          <FormItem label="旋转" :html-for="fieldId('field-29')"><InputNumber :id="fieldId('field-29')" :value="rotation" :min="-360" :max="360" @change="value => { if (typeof value === 'number') emit('rotate', value) }" /></FormItem>
          <FormItem v-if="showPlacement !== false" label="放置方式" :html-for="fieldId('field-30')"><Select :id="fieldId('field-30')" :value="shape.placement?.kind ?? 'position'" :options="[{value:'position',label:'随单元格移动，大小固定'},{value:'both',label:'随单元格移动并缩放'},{value:'none',label:'不随单元格移动或缩放'}]" @change="kind => emit('placement-kind', kind)" /></FormItem>
          <slot name="placement" />
          <Space><Checkbox :checked="shape.visible !== false" @change="event => emit('patch', {visible:event.target.checked})">可见</Checkbox><Checkbox :checked="shape.selectable !== false" @change="event => emit('patch', {selectable:event.target.checked})">可选择</Checkbox></Space>
        </template>
        </template>
      </Tabs>
    </Form>
    <div v-else :style="{color:token.colorTextSecondary}">选择一个形状以设置格式。</div>
  </Drawer>
</template>
<style scoped>
.shape-format-form :deep(.ant-form-item) { margin-bottom: 12px; }
.shape-format-form :deep(.ant-input-number) { width: 100%; }
.shape-error { margin-bottom: 12px; }
.shape-stop { display: grid; grid-template-columns: 1fr 1fr auto; align-items: center; gap: 8px; }
</style>
