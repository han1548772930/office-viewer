<script setup lang="ts">
import { computed, ref, watch } from 'vue'
import { Button, Checkbox, ColorPicker, FormItem, Input, InputNumber, Select, Space } from 'antdv-next'
import type { SheetWatermarkRichText, SheetWatermarkTextParagraph, SheetWatermarkTextRun, SheetWatermarkTextPaint } from '../../domain/sheet-watermark.ts'
import { cloneModel } from '../../domain/serialization.ts'
import SheetShapeTextWarpFields from './SheetShapeTextWarpFields.vue'
import SheetWatermarkPaintControl from './SheetWatermarkPaintControl.vue'
const props = defineProps<{ value: SheetWatermarkRichText; disabled: boolean }>()
const emit = defineEmits<{ 'update:value': [value: SheetWatermarkRichText] }>()
const paragraphIndex = ref(0), runIndex = ref(0)
const paragraph = computed(() => props.value.paragraphs[paragraphIndex.value]), run = computed(() => paragraph.value?.runs[runIndex.value])
const paragraphOptions = computed(() => props.value.paragraphs.map((_value, index) => ({ value: index, label: `第 ${index + 1} 段` })))
const runOptions = computed(() => paragraph.value?.runs.map((value, index) => ({ value: index, label: `片段 ${index + 1}：${value.text.replaceAll('\u2028', ' ').slice(0, 20) || '空白'}` })) ?? [])
const runCount = computed(() => props.value.paragraphs.reduce((count, paragraph) => count + paragraph.runs.length, 0))
const tabCount = computed(() => props.value.paragraphs.reduce((count, paragraph) => count + (paragraph.tabStops?.length ?? 0), 0))
const alignments = [{ value: 'left', label: '左对齐' }, { value: 'center', label: '居中' }, { value: 'right', label: '右对齐' }, { value: 'justify', label: '两端对齐' }] as const
const directions = [{ value: 'auto', label: '自动方向' }, { value: 'ltr', label: '从左到右' }, { value: 'rtl', label: '从右到左' }] as const
const rules = [{ value: 'auto', label: '倍数' }, { value: 'exact', label: '固定值（像素）' }, { value: 'atLeast', label: '最小值（像素）' }] as const
const anchors = [{ value: 'top', label: '顶部' }, { value: 'center', label: '居中' }, { value: 'bottom', label: '底部' }, { value: 'justify', label: '上下对齐' }, { value: 'distributed', label: '上下均匀分布' }] as const
const fits = [{ value: 'none', label: '保留字号' }, { value: 'shrink', label: '缩小以适应' }, { value: 'box', label: '拉伸以适应' }, { value: 'resize', label: '根据文字调整文本框' }] as const
const writingDirections = [{ value: 'horizontal', label: '横排' }, { value: 'vertical', label: '旋转 90°' }, { value: 'vertical270', label: '旋转 270°' }, { value: 'stacked', label: '逐字竖排' },
  { value: 'eastAsianVertical', label: '东亚竖排' }, { value: 'mongolianVertical', label: '蒙古文竖排' }, { value: 'wordArtVerticalRtl', label: '从右向左艺术字' }] as const
const overflowOptions = [{ value: 'clip', label: '裁剪到文本框' }, { value: 'overflow', label: '允许溢出' }] as const
const bodyFlags = [{ key: 'upright', label: '保持文字直立' }, { key: 'rightToLeftColumns', label: '从右向左排列文本栏' },
  { key: 'firstLastParagraphSpacing', label: '应用首段段前和末段段后间距' }, { key: 'anchorCenter', label: '居中文字整体' }] as const
const baselines = [{ value: 'baseline', label: '正常' }, { value: 'superscript', label: '上标' }, { value: 'subscript', label: '下标' }] as const
const tabAlignments = [{ value: 'left', label: '左对齐' }, { value: 'center', label: '居中' }, { value: 'right', label: '右对齐' },
  { value: 'decimal', label: '小数点' }, { value: 'bar', label: '竖线' }] as const
const leaders = [{ value: 'none', label: '无' }, { value: 'dots', label: '点线' }, { value: 'dashes', label: '虚线' },
  { value: 'underline', label: '下划线' }, { value: 'middleDots', label: '中点' }] as const
const boxFields = [{ key: 'width', label: '文本框宽度', min: 1 }, { key: 'height', label: '文本框高度', min: 1 },
  { key: 'marginLeft', label: '左内边距', min: 0 }, { key: 'marginRight', label: '右内边距', min: 0 },
  { key: 'marginTop', label: '上内边距', min: 0 }, { key: 'marginBottom', label: '下内边距', min: 0 }] as const
const paragraphFields = [{ key: 'spaceBefore', label: '段前间距', min: 0 }, { key: 'spaceAfter', label: '段后间距', min: 0 },
  { key: 'indentStart', label: '起始缩进', min: -100000 }, { key: 'indentEnd', label: '结束缩进', min: -100000 },
  { key: 'indentFirstLine', label: '首行缩进', min: -100000 }] as const
const path = ['config', 'text', 'richText']
watch(() => props.value.paragraphs.length, length => { paragraphIndex.value = Math.max(0, Math.min(paragraphIndex.value, length - 1)) })
watch(() => paragraphIndex.value, () => { runIndex.value = 0 })
watch(() => paragraph.value?.runs.length ?? 0, length => { runIndex.value = Math.max(0, Math.min(runIndex.value, length - 1)) })
function edit(change: (value: SheetWatermarkRichText) => void): void {
  if (props.disabled) return
  const value = cloneModel(props.value); change(value); emit('update:value', value)
}
function boxNumber(key: typeof boxFields[number]['key'], value: unknown): void {
  if (typeof value === 'number') edit(author => { author[key] = value })
}
function boxPercent(key: 'fontScale' | 'lineSpacingReduction', value: unknown): void {
  if (typeof value === 'number' && Number.isFinite(value)) edit(author => { author[key] = value / 100 })
}
function bodyNumber(key: 'rotation' | 'columnCount' | 'columnSpacing', value: unknown): void { if (typeof value === 'number' && Number.isFinite(value)) edit(author => { author[key] = value }) }
function bodyFlag(key: typeof bodyFlags[number]['key'], value: unknown): void { if (typeof value === 'boolean') edit(author => { author[key] = value }) }
function paragraphNumber(key: typeof paragraphFields[number]['key'] | 'lineHeight' | 'defaultTabSize', value: unknown): void {
  if (typeof value === 'number') edit(author => { const paragraph = author.paragraphs[paragraphIndex.value]; if (paragraph) paragraph[key] = value })
}
function runNumber(key: 'fontSize' | 'opacity', value: unknown): void {
  if (typeof value === 'number') edit(author => { const run = author.paragraphs[paragraphIndex.value]?.runs[runIndex.value]; if (run) { run[key] = value; if (key === 'opacity') delete run.paintGroup } })
}
function runPaint(value: SheetWatermarkTextPaint | undefined): void {
  edit(author => { const run = author.paragraphs[paragraphIndex.value]?.runs[runIndex.value]; if (!run) return; if (value) run.paint = value; else delete run.paint; delete run.paintGroup })
}
function runString(key: 'text' | 'fontFamily' | 'color', value: unknown): void {
  if (typeof value !== 'string') return
  edit(author => { const run = author.paragraphs[paragraphIndex.value]?.runs[runIndex.value]; if (run) run[key] = key === 'text' ? value.replace(/\r\n?|\n/gu, '\u2028') : value })
}
function runFlag(key: 'bold' | 'italic' | 'underline' | 'strike' | 'rightToLeft', value: unknown): void {
  if (typeof value === 'boolean') edit(author => { const run = author.paragraphs[paragraphIndex.value]?.runs[runIndex.value]; if (run) run[key] = value })
}
function tabNumber(index: number, value: unknown): void {
  if (typeof value === 'number' && Number.isFinite(value)) edit(author => { const tab = author.paragraphs[paragraphIndex.value]?.tabStops?.[index]; if (tab) tab.position = value })
}
function tabChoice(index: number, key: 'align' | 'leader', value: unknown): void {
  edit(author => {
    const tab = author.paragraphs[paragraphIndex.value]?.tabStops?.[index]; if (!tab) return
    if (key === 'align') { const option = tabAlignments.find(option => option.value === value); if (option) tab.align = option.value }
    else { const option = leaders.find(option => option.value === value); if (option) tab.leader = option.value }
  })
}
function addTab(): void {
  if (tabCount.value >= 4096) return
  edit(author => {
    const paragraph = author.paragraphs[paragraphIndex.value]; if (!paragraph) return
    const stops = paragraph.tabStops ??= [], position = Math.max(0, ...stops.map(stop => stop.position)) + (paragraph.defaultTabSize ?? 48)
    if (position <= 100000) stops.push({ position, align: 'left', leader: 'none' })
  })
}
function removeTab(index: number): void { edit(author => { author.paragraphs[paragraphIndex.value]?.tabStops?.splice(index, 1) }) }
function paragraphChoice(key: 'align' | 'direction' | 'spacingRule', value: unknown): void {
  edit(author => {
    const paragraph = author.paragraphs[paragraphIndex.value]; if (!paragraph) return
    if (key === 'align') { const option = alignments.find(option => option.value === value); if (option) paragraph.align = option.value }
    if (key === 'direction') { const option = directions.find(option => option.value === value); if (option) paragraph.direction = option.value }
    if (key === 'spacingRule') {
      const option = rules.find(option => option.value === value); if (!option) return
      const height = Math.max(1, ...paragraph.runs.map(run => run.fontSize)) * 1.2
      if (paragraph.spacingRule === 'auto' && option.value !== 'auto') paragraph.lineHeight *= height
      if (paragraph.spacingRule !== 'auto' && option.value === 'auto') paragraph.lineHeight = Math.min(100, paragraph.lineHeight / height)
      paragraph.spacingRule = option.value
    }
  })
}
function boxChoice(key: 'anchor' | 'fit' | 'direction' | 'overflowX' | 'overflowY', value: unknown): void {
  edit(author => {
    if (key === 'anchor') { const option = anchors.find(option => option.value === value); if (option) author.anchor = option.value }
    if (key === 'fit') { const option = fits.find(option => option.value === value); if (option) author.fit = option.value }
    if (key === 'direction') { const option = writingDirections.find(option => option.value === value); if (option) author.direction = option.value }
    if (key === 'overflowX' || key === 'overflowY') { const option = overflowOptions.find(option => option.value === value); if (option) author[key] = option.value }
  })
}
function baseline(value: unknown): void {
  const option = baselines.find(option => option.value === value)
  if (option) edit(author => { const run = author.paragraphs[paragraphIndex.value]?.runs[runIndex.value]; if (run) run.verticalAlign = option.value })
}
function add(kind: 'paragraph' | 'run'): void {
  if (runCount.value >= 4096 || kind === 'paragraph' && props.value.paragraphs.length >= 256) return
  const source = run.value
  if (!source) return
  edit(author => {
    const paragraph = author.paragraphs[paragraphIndex.value]; if (!paragraph) return
    const next: SheetWatermarkTextRun = { ...source, text: '' }
    delete next.paintGroup
    if (kind === 'paragraph') {
      const value: SheetWatermarkTextParagraph = { ...paragraph, runs: [next] }
      author.paragraphs.splice(paragraphIndex.value + 1, 0, value)
    } else paragraph.runs.splice(runIndex.value + 1, 0, next)
  })
  if (kind === 'paragraph') { paragraphIndex.value++; runIndex.value = 0 } else runIndex.value++
}
function remove(kind: 'paragraph' | 'run'): void {
  if (kind === 'paragraph' ? props.value.paragraphs.length <= 1 : (paragraph.value?.runs.length ?? 0) <= 1) return
  edit(author => { if (kind === 'paragraph') author.paragraphs.splice(paragraphIndex.value, 1); else author.paragraphs[paragraphIndex.value]?.runs.splice(runIndex.value, 1) })
  if (kind === 'paragraph') { paragraphIndex.value = Math.max(0, paragraphIndex.value - 1); runIndex.value = 0 } else runIndex.value = Math.max(0, runIndex.value - 1)
}
function move(kind: 'paragraph' | 'run', delta: -1 | 1): void {
  const index = kind === 'paragraph' ? paragraphIndex.value : runIndex.value, length = kind === 'paragraph' ? props.value.paragraphs.length : paragraph.value?.runs.length ?? 0
  if (index + delta < 0 || index + delta >= length) return
  edit(author => {
    if (kind === 'paragraph') { const [value] = author.paragraphs.splice(index, 1); if (value) author.paragraphs.splice(index + delta, 0, value) }
    else { const runs = author.paragraphs[paragraphIndex.value]?.runs; if (runs) { const [value] = runs.splice(index, 1); if (value) runs.splice(index + delta, 0, value) } }
  })
  if (kind === 'paragraph') paragraphIndex.value += delta; else runIndex.value += delta
}
</script>
<template>
  <div class="rich-watermark-fields">
    <FormItem :preserve="true" v-for="field in boxFields" :key="field.key" :label="`${field.label}（像素）`" :name="[...path, field.key]">
      <InputNumber :value="value[field.key]" :min="field.min" :max="100000" :disabled="disabled" :aria-label="`水印${field.label}`" @change="boxNumber(field.key, $event)" />
    </FormItem>
    <FormItem :preserve="true" label="垂直位置" :name="[...path, 'anchor']"><Select :value="value.anchor" :options="[...anchors]" :disabled="disabled" aria-label="水印文本框垂直位置" @update:value="boxChoice('anchor', $event)" /></FormItem>
    <FormItem :preserve="true" label="文字适应" :name="[...path, 'fit']"><Select :value="value.fit" :options="[...fits]" :disabled="disabled" aria-label="水印文本框文字适应" @update:value="boxChoice('fit', $event)" /></FormItem>
    <FormItem :preserve="true" label="文本框文字方向" :name="[...path, 'direction']"><Select :value="value.direction ?? 'horizontal'" :options="[...writingDirections]" :disabled="disabled" aria-label="水印文本框文字方向" @update:value="boxChoice('direction', $event)" /></FormItem>
    <FormItem :preserve="true" label="文字独立旋转（度）" :name="[...path, 'rotation']"><InputNumber :value="value.rotation ?? 0" :min="-360000" :max="360000" :disabled="disabled" aria-label="水印文字独立旋转" @change="bodyNumber('rotation', $event)" /></FormItem>
    <FormItem :preserve="true" label="文本栏数" :name="[...path, 'columnCount']"><InputNumber :value="value.columnCount ?? 1" :min="1" :max="16" :precision="0" :disabled="disabled" aria-label="水印文本栏数" @change="bodyNumber('columnCount', $event)" /></FormItem>
    <FormItem :preserve="true" label="栏间距（像素）" :name="[...path, 'columnSpacing']"><InputNumber :value="value.columnSpacing ?? 0" :min="0" :max="100000" :disabled="disabled" aria-label="水印文本栏间距" @change="bodyNumber('columnSpacing', $event)" /></FormItem>
    <FormItem :preserve="true" label="水平溢出" :name="[...path, 'overflowX']"><Select :value="value.overflowX ?? 'clip'" :options="[...overflowOptions]" :disabled="disabled" aria-label="水印水平溢出" @update:value="boxChoice('overflowX', $event)" /></FormItem>
    <FormItem :preserve="true" label="垂直溢出" :name="[...path, 'overflowY']"><Select :value="value.overflowY ?? 'clip'" :options="[...overflowOptions]" :disabled="disabled" aria-label="水印垂直溢出" @update:value="boxChoice('overflowY', $event)" /></FormItem>
    <FormItem :preserve="true" label="字号缩放（%）" :name="[...path, 'fontScale']"><InputNumber :value="(value.fontScale ?? 1) * 100" :min="0.001" :max="100" :step="1" :disabled="disabled" aria-label="水印字号缩放" @change="boxPercent('fontScale', $event)" /></FormItem>
    <FormItem :preserve="true" label="行距压缩（%）" :name="[...path, 'lineSpacingReduction']"><InputNumber :value="(value.lineSpacingReduction ?? 0) * 100" :min="0" :max="99.999" :step="1" :disabled="disabled" aria-label="水印行距压缩" @change="boxPercent('lineSpacingReduction', $event)" /></FormItem>
    <FormItem :preserve="true" label="自动换行" :name="[...path, 'wrap']"><Checkbox :checked="value.wrap" :disabled="disabled" @update:checked="checked => { if (typeof checked === 'boolean') edit(value => { value.wrap = checked }) }">在文本框中换行</Checkbox></FormItem>
    <FormItem v-for="field in bodyFlags" :key="field.key" :preserve="true" :label="field.label" :name="[...path, field.key]"><Checkbox :checked="value[field.key] === true" :disabled="disabled" @update:checked="bodyFlag(field.key, $event)">{{ field.label }}</Checkbox></FormItem>
    <SheetShapeTextWarpFields :value="value.warp" :disabled="disabled" :name-prefix="[...path, 'warp']" @update:value="warp => edit(author => { if (warp) author.warp = warp; else delete author.warp })" />
  </div>
  <FormItem :preserve="true" label="编辑段落">
    <Select v-model:value="paragraphIndex" :options="paragraphOptions" :disabled="disabled" aria-label="水印当前段落" />
    <Space wrap class="rich-watermark-actions">
      <Button size="small" :disabled="disabled || value.paragraphs.length >= 256 || runCount >= 4096" @click="add('paragraph')">添加段落</Button>
      <Button size="small" :disabled="disabled || value.paragraphs.length <= 1" @click="remove('paragraph')">删除段落</Button>
      <Button size="small" :disabled="disabled || paragraphIndex === 0" @click="move('paragraph', -1)">上移段落</Button>
      <Button size="small" :disabled="disabled || paragraphIndex >= value.paragraphs.length - 1" @click="move('paragraph', 1)">下移段落</Button>
    </Space>
  </FormItem>
  <div v-if="paragraph" class="rich-watermark-fields">
    <FormItem :preserve="true" label="段落对齐" :name="[...path, 'paragraphs', paragraphIndex, 'align']"><Select :value="paragraph.align" :options="[...alignments]" :disabled="disabled" aria-label="水印段落对齐" @update:value="paragraphChoice('align', $event)" /></FormItem>
    <FormItem :preserve="true" label="段落方向" :name="[...path, 'paragraphs', paragraphIndex, 'direction']"><Select :value="paragraph.direction" :options="[...directions]" :disabled="disabled" aria-label="水印段落方向" @update:value="paragraphChoice('direction', $event)" /></FormItem>
    <FormItem :preserve="true" label="行距类型" :name="[...path, 'paragraphs', paragraphIndex, 'spacingRule']"><Select :value="paragraph.spacingRule" :options="[...rules]" :disabled="disabled" aria-label="水印段落行距类型" @update:value="paragraphChoice('spacingRule', $event)" /></FormItem>
    <FormItem :preserve="true" label="行距" :name="[...path, 'paragraphs', paragraphIndex, 'lineHeight']"><InputNumber :value="paragraph.lineHeight" :min="0.01" :max="paragraph.spacingRule === 'auto' ? 100 : 100000" :disabled="disabled" aria-label="水印段落行距" @change="paragraphNumber('lineHeight', $event)" /></FormItem>
    <FormItem :preserve="true" label="默认制表间距（像素）" :name="[...path, 'paragraphs', paragraphIndex, 'defaultTabSize']"><InputNumber :value="paragraph.defaultTabSize ?? 48" :min="0.01" :max="100000" :disabled="disabled" aria-label="水印默认制表间距" @change="paragraphNumber('defaultTabSize', $event)" /></FormItem>
    <FormItem :preserve="true" v-for="field in paragraphFields" :key="field.key" :label="`${field.label}（像素）`" :name="[...path, 'paragraphs', paragraphIndex, field.key]">
      <InputNumber :value="paragraph[field.key]" :min="field.min" :max="100000" :disabled="disabled" :aria-label="`水印${field.label}`" @change="paragraphNumber(field.key, $event)" />
    </FormItem>
  </div>
  <template v-if="paragraph">
    <FormItem :preserve="true" label="制表位"><Button size="small" :disabled="disabled || tabCount >= 4096" @click="addTab">添加制表位</Button></FormItem>
    <div v-for="(tab, index) in paragraph.tabStops ?? []" :key="index" class="rich-watermark-fields">
      <FormItem :preserve="true" :label="`制表位 ${index + 1}（像素）`" :name="[...path, 'paragraphs', paragraphIndex, 'tabStops', index, 'position']"><InputNumber :value="tab.position" :min="0" :max="100000" :disabled="disabled" :aria-label="`水印制表位${index + 1}位置`" @change="tabNumber(index, $event)" /></FormItem>
      <FormItem :preserve="true" label="制表对齐" :name="[...path, 'paragraphs', paragraphIndex, 'tabStops', index, 'align']"><Select :value="tab.align" :options="[...tabAlignments]" :disabled="disabled" :aria-label="`水印制表位${index + 1}对齐`" @update:value="tabChoice(index, 'align', $event)" /></FormItem>
      <FormItem :preserve="true" label="前导符" :name="[...path, 'paragraphs', paragraphIndex, 'tabStops', index, 'leader']"><Select :value="tab.leader" :options="[...leaders]" :disabled="disabled" :aria-label="`水印制表位${index + 1}前导符`" @update:value="tabChoice(index, 'leader', $event)" /></FormItem>
      <FormItem :preserve="true" label="制表操作"><Button size="small" :disabled="disabled" @click="removeTab(index)">删除制表位</Button></FormItem>
    </div>
  </template>
  <FormItem :preserve="true" v-if="paragraph" label="编辑文字片段">
    <Select v-model:value="runIndex" :options="runOptions" :disabled="disabled" aria-label="水印当前文字片段" />
    <Space wrap class="rich-watermark-actions">
      <Button size="small" :disabled="disabled || runCount >= 4096" @click="add('run')">添加片段</Button>
      <Button size="small" :disabled="disabled || paragraph.runs.length <= 1" @click="remove('run')">删除片段</Button>
      <Button size="small" :disabled="disabled || runIndex === 0" @click="move('run', -1)">前移片段</Button>
      <Button size="small" :disabled="disabled || runIndex >= paragraph.runs.length - 1" @click="move('run', 1)">后移片段</Button>
    </Space>
  </FormItem>
  <template v-if="run">
    <FormItem :preserve="true" label="片段文字" :name="[...path, 'paragraphs', paragraphIndex, 'runs', runIndex, 'text']">
      <Input.TextArea :value="run.text.replaceAll('\u2028', '\n')" :rows="3" :maxlength="32768" :disabled="disabled" aria-label="水印片段文字" @update:value="runString('text', $event)" />
    </FormItem>
    <div class="rich-watermark-fields">
      <FormItem :preserve="true" label="片段字体" :name="[...path, 'paragraphs', paragraphIndex, 'runs', runIndex, 'fontFamily']"><Input :value="run.fontFamily" :maxlength="256" :disabled="disabled" aria-label="水印片段字体" @update:value="runString('fontFamily', $event)" /></FormItem>
      <FormItem :preserve="true" label="片段字号（像素）" :name="[...path, 'paragraphs', paragraphIndex, 'runs', runIndex, 'fontSize']"><InputNumber :value="run.fontSize" :min="1" :max="512" :disabled="disabled" aria-label="水印片段字号" @change="runNumber('fontSize', $event)" /></FormItem>
      <FormItem :preserve="true" label="片段文字颜色" :name="[...path, 'paragraphs', paragraphIndex, 'runs', runIndex, 'color']"><ColorPicker :value="run.color" :disabled="disabled" format="rgb" @change="(_value, css) => runString('color', css)" /></FormItem>
      <FormItem :preserve="true" label="片段绘图样式" :name="[...path, 'paragraphs', paragraphIndex, 'runs', runIndex, 'paint']"><SheetWatermarkPaintControl :value="run.paint" :color="run.color" :width="value.width" :height="value.height" :disabled="disabled" @update:value="runPaint" /></FormItem>
      <FormItem :preserve="true" label="片段不透明度" :name="[...path, 'paragraphs', paragraphIndex, 'runs', runIndex, 'opacity']"><InputNumber :value="run.opacity" :min="0" :max="1" :step="0.05" :disabled="disabled" aria-label="水印片段不透明度" @change="runNumber('opacity', $event)" /></FormItem>
      <FormItem :preserve="true" label="片段字体样式">
        <Checkbox :checked="run.bold" :disabled="disabled" @update:checked="runFlag('bold', $event)">加粗</Checkbox><Checkbox :checked="run.italic" :disabled="disabled" @update:checked="runFlag('italic', $event)">斜体</Checkbox>
        <Checkbox :checked="run.underline" :disabled="disabled" @update:checked="runFlag('underline', $event)">下划线</Checkbox><Checkbox :checked="run.strike" :disabled="disabled" @update:checked="runFlag('strike', $event)">删除线</Checkbox>
      </FormItem>
      <FormItem :preserve="true" label="片段上下标" :name="[...path, 'paragraphs', paragraphIndex, 'runs', runIndex, 'verticalAlign']"><Select :value="run.verticalAlign" :options="[...baselines]" :disabled="disabled" aria-label="水印片段上下标" @update:value="baseline" /></FormItem>
      <FormItem :preserve="true" label="片段方向" :name="[...path, 'paragraphs', paragraphIndex, 'runs', runIndex, 'rightToLeft']"><Checkbox :checked="run.rightToLeft === true" :disabled="disabled" @update:checked="runFlag('rightToLeft', $event)">从右到左输入</Checkbox></FormItem>
    </div>
  </template>
</template>
<style scoped>
.rich-watermark-fields { display: grid; grid-template-columns: repeat(2, minmax(0, 1fr)); column-gap: 16px; }
.rich-watermark-fields :deep(.ant-input-number) { width: 100%; }
.rich-watermark-actions { margin-top: 8px; }
@media (max-width: 480px) { .rich-watermark-fields { grid-template-columns: minmax(0, 1fr); } }
</style>
