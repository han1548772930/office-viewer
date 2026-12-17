<script setup lang="ts">
import { PdfObjectKind } from '../../features/pdf/pdf-kinds.ts'
import { computed, nextTick, onBeforeUnmount, ref, useId, watch } from 'vue'
import { Alert, AutoComplete, Button, Checkbox, ColorPicker, Divider, Form, FormItem, Input, InputNumber, Select, Tooltip, theme } from 'antdv-next'
import { ArrowDown, ArrowDownToLine, ArrowUp, ArrowUpToLine, ImageUp, RotateCcw, Trash2, X } from 'lucide-vue-next'
import type { PdfContentObject, PdfContentObjectInput } from '../../api/pdf-facade.ts'
import { PDF_COMMANDS } from '../../api/pdf-facade.ts'
import { PDF_WORKBENCH_ACTIONS as actions } from '../../features/pdf/pdf-workbench-actions.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import { normalizePdfStructuredContent, type PdfStructuredContent, type PdfTableContent } from '../../features/pdf/pdf-structured-content.ts'
import { pdfTableRangeAtCell, type PdfTableCellPosition } from '../../features/pdf/pdf-table-structure.ts'
import { normalizePdfWordArt, type PdfWordArtStyle } from '../../features/pdf/pdf-word-art.ts'
import PdfStructuredContentFields from './PdfStructuredContentFields.vue'
import PdfTableContentFields from './PdfTableContentFields.vue'
import PdfWordArtFields from './PdfWordArtFields.vue'
import PdfTextSpacingFields from './PdfTextSpacingFields.vue'
import PdfFontSizeField from './PdfFontSizeField.vue'
import { pdfFontFamilyOptions } from '../../features/pdf/pdf-font-controls.ts'
import { pdfInspectorPointChange, pdfPointsToCssPx } from '../../features/pdf/pdf-unit-controls.ts'
import type { OfficeFontList } from '../../platform/ribbon/ribbon-fonts.ts'
import { annotationHex, annotationRgb } from './pdf-annotation-tools.ts'
import { pdfContentObjectDraftUpdate, type PdfContentObjectDraftContext } from '../../features/pdf/pdf-content-object-draft.ts'
import type { PdfDividerStrokeStyle } from '../../features/pdf/pdf-content-object-model.ts'
import { PDF_DIVIDER_DEFAULT_WIDTH, pdfDividerWidthOptions, pdfDividerWidthPatch, pdfDividerWidthValue } from '../../features/pdf/pdf-divider-properties.ts'

const props = defineProps<{
  objects?: readonly PdfContentObject[]
  object?: PdfContentObject; page: PdfPage; revision: number; index: number; count: number; focusText: number; editable: boolean
  pageGeometryDisabled?: boolean
  cropAvailable?: boolean
  fontList?: OfficeFontList
  tableCell?: PdfTableCellPosition
  interactionOwner?: unknown
  interactionCurrent?: (owner: unknown, revision: number, pageId: string) => boolean
  isActionDisabled?: (action: string) => boolean
  applyPatch: (id: string, value: Partial<PdfContentObjectInput>, revision: number) => boolean
}>()
const emit = defineEmits<{
  objectState: [pageId: string, objectId: string, value: 'show' | 'hide' | 'lock' | 'unlock']
  close: []
  insertText: []
  pageGeometry: []
  remove: []
  layer: [direction: 'front' | 'back' | 'forward' | 'backward']
  replaceImage: []
  cropImage: []
  selectTableCell: [cell: PdfTableCellPosition]
}>()
const { token } = theme.useToken()
const fieldsId = useId()
const host = ref<HTMLElement>()
const tableEditor = ref<{ selectedId: () => string }>()
const error = ref('')
const composing = ref(false)
const conflicted = ref(false)
const blocked = (action: string) => props.isActionDisabled?.(action) === true
const pageSize = computed(() => props.page.rotation % 180 === 0 ? { width: props.page.width, height: props.page.height } : { width: props.page.height, height: props.page.width })
const labels: Record<PdfContentObject['kind'], string> = {
  text: '文本框', rectangle: '矩形', ellipse: '椭圆', line: '直线', divider: '分割线', image: '图片',
  paragraph: '段落', list: '列表', table: '表格',
}
const inspectedId = ref<string>()
watch(() => props.page.id, () => { inspectedId.value = undefined })
const inspected = computed(() => props.object ?? props.objects?.find(item => item.id === inspectedId.value) ?? props.objects?.[0])
const objectOptions = computed(() => props.objects?.map((item, index) => ({ value: item.id,
  label: `${index + 1}. ${item.chart ? '图表' : item.wordArt ? '艺术字' : labels[item.kind]}${item.visible === false ? ' · 已隐藏' : ''}${item.locked ? ' · 已锁定' : ''}`,
})))
const stateDisabled = computed(() => !props.editable || composing.value || conflicted.value || blocked(actions.objectState) || blocked(PDF_COMMANDS.updateContentObject))
function changeState(key: 'visible' | 'locked', value: boolean) {
  const item = inspected.value
  if (!item || stateDisabled.value || props.interactionCurrent && !props.interactionCurrent(props.interactionOwner, props.revision, props.page.id)) return
  emit('objectState', props.page.id, item.id, key === 'visible' ? value ? 'show' : 'hide' : value ? 'lock' : 'unlock')
}
const hasTextAndFill = computed(() => props.object?.kind === PdfObjectKind.TEXT || props.object?.kind === PdfObjectKind.RECTANGLE || props.object?.kind === PdfObjectKind.ELLIPSE)
const tableAxesSwapped = computed(() => props.object && (props.page.rotation - props.object.basisRotation) % 180 !== 0)
const cropLabels = ['左侧裁剪', '顶部裁剪', '右侧裁剪', '底部裁剪']
const alignmentOptions = [{ value: 'left', label: '居左' }, { value: 'center', label: '居中' }, { value: 'right', label: '居右' }, { value: 'justify', label: '两端对齐' }]
const directionOptions = [{ value: 'ltr', label: '从左到右' }, { value: 'rtl', label: '从右到左' }, { value: 'vertical', label: '竖排' }]
const fixedFrameOptions = [{ value: 'none', label: '不自动适配' }, { value: 'shrinkText', label: '缩小文字' }]
const paragraphFitOptions = [...fixedFrameOptions, { value: 'resizeShape', label: '调整框高' }]

interface Draft {
  x: number | null; y: number | null; width: number | null; height: number | null; angle: number | null
  fillEnabled: boolean; fill: string; strokeEnabled: boolean; stroke: string; lineWidth: number | null
  text: string; fontName: string; fontSize: number | null; bold: boolean; italic: boolean; underline: boolean; strikeout: boolean; textColor: string
  horizontalScale: number | null; charSpacing: number | null
  alignment: PdfContentObject['alignment']; direction: PdfContentObject['direction']; wrap: boolean; flipX: boolean; flipY: boolean
  crop: [number | null, number | null, number | null, number | null]
  imageOpacity: number | null
  body?: PdfStructuredContent
  autoFit: NonNullable<PdfContentObject['autoFit']>
  wordArt?: PdfWordArtStyle
  dividerStyle?: PdfDividerStrokeStyle
}

const draft = ref<Draft>()
const fontOptions = computed(() => pdfFontFamilyOptions(draft.value?.fontName, props.fontList))
const dividerWidthOptions = computed(() => pdfDividerWidthOptions(draft.value?.lineWidth ?? PDF_DIVIDER_DEFAULT_WIDTH))
const dividerWidthValue = computed(() => pdfDividerWidthValue(draft.value?.lineWidth ?? PDF_DIVIDER_DEFAULT_WIDTH, draft.value?.strokeEnabled ?? false))
let baseline: Draft | undefined
let owner: PdfContentObjectDraftContext | undefined
let applying = false
let disposed = false
let focusGeneration = 0
const rounded = (value: number) => Math.round(value * 1000) / 1000

function updatePointField(field: 'x' | 'y' | 'width' | 'height' | 'lineWidth', value: unknown): void {
  if (!draft.value || !owner || composing.value || conflicted.value || !props.editable
    || blocked(PDF_COMMANDS.updateContentObject) || !current(owner)) return
  try { draft.value[field] = pdfInspectorPointChange(draft.value[field], value) }
  catch { error.value = '请输入有效的对象位置、尺寸或描边宽度。' }
}

function hasChanges(before: Draft, value: Draft): boolean {
  const keys = Object.keys(before) as Array<keyof Draft>
  return keys.some(key => key === 'crop' ? before.crop.some((edge, index) => !Object.is(edge, value.crop[index])) : !Object.is(before[key], value[key]))
}

function context(): PdfContentObjectDraftContext | undefined {
  const object = props.object, page = props.page
  return object && { owner: props.interactionOwner, object, objectId: object.id, pageId: page.id, revision: props.revision,
    width: page.width, height: page.height, rotation: page.rotation }
}

function current(value: PdfContentObjectDraftContext, revision = value.revision): boolean {
  if (disposed || props.interactionOwner !== value.owner || props.object?.id !== value.objectId || props.page.id !== value.pageId) return false
  try { return props.interactionCurrent?.(value.owner, revision, value.pageId) ?? props.revision === revision } catch { return false }
}

function resetDraft(value = context()): void {
  error.value = ''
  composing.value = false
  conflicted.value = false
  focusGeneration++
  if (!value) { draft.value = undefined; baseline = undefined; owner = undefined; return }
  const object = value.object
  const [left, top, right, bottom] = object.bounds, { width, height } = pageSize.value
  const crop = object.image?.crop ?? [0, 0, 1, 1]
  baseline = {
    x: left * width, y: top * height, width: (right - left) * width, height: (bottom - top) * height, angle: object.angle,
    fillEnabled: !!object.fill, fill: annotationHex(object.fill ?? [1, 1, 1]), strokeEnabled: !!object.stroke, stroke: annotationHex(object.stroke ?? [0, 0, 0]),
    lineWidth: object.lineWidth, text: object.text, fontName: object.fontName, fontSize: object.fontSize, bold: object.bold, italic: object.italic,
    underline: object.underline ?? false, strikeout: object.strikeout ?? false,
    horizontalScale: object.horizontalScale ?? 100, charSpacing: object.charSpacing ?? 0,
    textColor: annotationHex(object.textColor), alignment: object.alignment, direction: object.direction, wrap: object.wrap, flipX: object.flipX, flipY: object.flipY ?? false,
    crop: [rounded(crop[0] * 100), rounded(crop[1] * 100), rounded((1 - crop[2]) * 100), rounded((1 - crop[3]) * 100)],
    imageOpacity: (object.image?.opacity ?? 1) * 100,
    body: object.body,
    autoFit: object.autoFit ?? 'none',
    wordArt: object.wordArt,
    dividerStyle: object.dividerStyle,
  }
  draft.value = { ...baseline, crop: [...baseline.crop] }
  owner = value
}

function reloadDraft(): void {
  const value = context()
  if (!applying && !composing.value && value && current(value)) resetDraft(value)
}

watch([() => props.object, () => props.revision, () => props.page, () => props.interactionOwner, composing], () => {
  const value = context()
  if (!value) { resetDraft(); return }
  const update = pdfContentObjectDraftUpdate(owner, value, composing.value || !!(baseline && draft.value && hasChanges(baseline, draft.value)))
  if (update === 'retain') { owner = value; if (conflicted.value) error.value = ''; conflicted.value = false; return }
  if (update === 'conflict') { conflicted.value = true; error.value = '对象或页面已更改。当前输入已保留，请重新载入最新属性后再编辑。'; return }
  resetDraft(value)
}, { immediate: true })

watch(() => props.focusText, value => {
  if (value && (props.object?.kind === PdfObjectKind.TEXT || props.object?.body)) {
    const value = context(), element = host.value, generation = ++focusGeneration
    void nextTick(() => {
      const target = host.value
      if (!value || !target?.isConnected || element && target !== element || generation !== focusGeneration || !current(value)
        || composing.value || !props.editable || conflicted.value) return
      target.querySelector<HTMLTextAreaElement>('textarea')?.focus({ preventScroll: !props.object?.body && !props.object?.wordArt })
    })
  }
}, { immediate: true, flush: 'post' })

function selectSavedTableCell(id: string): void {
  const table = props.object?.body
  if (table?.kind !== PdfObjectKind.TABLE) return
  const index = table.cells.findIndex(cell => cell.id === id)
  if (index < 0) return
  const row = Math.floor(index / table.columnCount), column = index % table.columnCount
  const range = pdfTableRangeAtCell(table, { row, column })
  if (range.top === row && range.left === column) emit('selectTableCell', { row, column })
}

function updateBody(body: PdfStructuredContent): void {
  if (draft.value && props.editable) {
    draft.value.body = body
    if (!conflicted.value) error.value = ''
  }
}

function resizeTable(body: PdfTableContent, axis: 'row' | 'column', extent: number): void {
  if (!draft.value || !props.editable || composing.value) return
  const dimension = (axis === 'row') !== Boolean(tableAxesSwapped.value) ? 'height' : 'width'
  const offset = dimension === 'width' ? draft.value.x : draft.value.y
  if (offset === null || offset + extent > pageSize.value[dimension] + .001) {
    error.value = '调整后的表格超出页面范围。'
    return
  }
  draft.value[dimension] = extent
  updateBody(body)
}

function requestRemoveObject(): void {
  if (applying || blocked(actions.removeObject)) return
  const object = props.object, context = owner
  if (composing.value) { error.value = '请完成当前输入法组字。'; return }
  if (!props.editable || !object || !context || conflicted.value || !current(context) || context.revision !== props.revision) {
    error.value = '当前对象已更改或无法编辑。'
    return
  }
  // Deleting the object also discards its unsubmitted property draft. Do not
  // commit that draft first: removal must remain a single content transaction.
  // Keep the draft until the owning command accepts removal, so a refusal
  // leaves the user's input intact. The object watcher clears it on success.
  applying = true
  try { emit('remove') } finally { applying = false }
}

function requestDeleteTable(axis: 'row' | 'column'): void {
  const table = draft.value?.body
  if (table?.kind !== PdfObjectKind.TABLE || (axis === 'row' ? table.rowCount : table.columnCount) !== 1) return
  requestRemoveObject()
}

function commitDraft(): boolean {
  if (applying) return false
  if (composing.value) { error.value = '请完成当前输入法组字。'; return false }
  if (conflicted.value) return false
  const object = props.object, value = draft.value, before = baseline, context = owner
  if (!value || !before || !hasChanges(before, value)) { error.value = ''; return true }
  if (blocked(PDF_COMMANDS.updateContentObject)) { error.value = '当前暂时无法应用对象属性，请稍后重试。'; return false }
  if (!props.editable || !object || !context || !current(context) || context.revision !== props.revision) {
    error.value = '当前对象已更改或无法编辑。'
    return false
  }
  const { width: pageWidth, height: pageHeight } = pageSize.value
  const { x, y, width, height, angle, fontSize, lineWidth, horizontalScale, charSpacing } = value
  const geometryChanged = value.x !== before.x || value.y !== before.y || value.width !== before.width || value.height !== before.height
  const fill = value.fillEnabled ? annotationRgb(value.fill) : null, stroke = value.strokeEnabled ? annotationRgb(value.stroke) : null
  const textColor = annotationRgb(value.textColor)
  if (x == null || y == null || width == null || height == null || angle == null || fontSize == null || lineWidth == null || horizontalScale == null || charSpacing == null
    || ![x, y, width, height, angle, fontSize, lineWidth, horizontalScale, charSpacing].every(Number.isFinite)
    || (object.kind === PdfObjectKind.LINE ? width < 0 || height < 0 || width + height <= 0 : width <= 0 || height <= 0)
    || (geometryChanged && (x < 0 || y < 0 || x + width > pageWidth + .001 || y + height > pageHeight + .001)) || fontSize < 1 || fontSize > 288
    || lineWidth < 0 || lineWidth > 72 || object.kind === PdfObjectKind.DIVIDER && lineWidth === 0
    || fill === undefined || stroke === undefined || !textColor || !value.fontName.trim()) {
    error.value = '请输入页面内的有效尺寸、位置及格式。'
    return false
  }
  const patch: Partial<PdfContentObjectInput> = {}
  if (geometryChanged) patch.bounds = [x / pageWidth, y / pageHeight, Math.min(1, (x + width) / pageWidth), Math.min(1, (y + height) / pageHeight)]
  if (angle !== before.angle) patch.angle = angle
  if (value.fillEnabled !== before.fillEnabled || value.fill !== before.fill) patch.fill = fill
  if (value.strokeEnabled !== before.strokeEnabled || value.stroke !== before.stroke) patch.stroke = stroke
  if (lineWidth !== before.lineWidth) patch.lineWidth = lineWidth
  if (value.dividerStyle !== before.dividerStyle) patch.dividerStyle = value.dividerStyle
  if (fontSize !== before.fontSize) patch.fontSize = fontSize
  if (horizontalScale !== before.horizontalScale) patch.horizontalScale = horizontalScale
  if (charSpacing !== before.charSpacing) patch.charSpacing = charSpacing
  if (value.textColor !== before.textColor) patch.textColor = textColor
  if (value.text !== before.text) patch.text = value.text
  if (value.fontName !== before.fontName) patch.fontName = value.fontName
  if (value.bold !== before.bold) patch.bold = value.bold
  if (value.italic !== before.italic) patch.italic = value.italic
  if (value.underline !== before.underline) patch.underline = value.underline
  if (value.strikeout !== before.strikeout) patch.strikeout = value.strikeout
  if (value.wrap !== before.wrap) patch.wrap = value.wrap
  if (value.autoFit !== before.autoFit) patch.autoFit = value.autoFit
  if (value.alignment !== before.alignment) patch.alignment = value.alignment
  if (value.direction !== before.direction) patch.direction = value.direction
  if (value.flipX !== before.flipX) patch.flipX = value.flipX
  if (value.flipY !== before.flipY) patch.flipY = value.flipY
  if (value.wordArt && value.wordArt !== before.wordArt) {
    try {
      const wordArt = normalizePdfWordArt(value.wordArt)
      if (JSON.stringify(wordArt) !== JSON.stringify(before.wordArt)) patch.wordArt = wordArt
    } catch {
      error.value = '请检查艺术字变形及外观参数。'
      return false
    }
  }
  if (value.body && value.body !== before.body) {
    try {
      const body = normalizePdfStructuredContent(value.body)
      if (JSON.stringify(body) !== JSON.stringify(before.body)) patch.body = body
    } catch {
      error.value = '请检查内容长度、段落样式或表格尺寸。'
      return false
    }
  }
  if (object.image && value.crop.some((edge, index) => before.crop[index] !== edge)) {
    const [left, top, right, bottom] = value.crop
    if (left == null || top == null || right == null || bottom == null || ![left, top, right, bottom].every(edge => Number.isFinite(edge) && edge >= 0)
      || left + right >= 100 || top + bottom >= 100) { error.value = '裁剪后必须保留有效的图片区域。'; return false }
    patch.image = { ...object.image, crop: [left / 100, top / 100, 1 - right / 100, 1 - bottom / 100] }
  }
  if (object.image && value.imageOpacity !== before.imageOpacity) {
    const opacity = value.imageOpacity
    if (opacity === null || !Number.isFinite(opacity) || opacity < 0 || opacity > 100) {
      error.value = '图片不透明度必须在 0% 至 100% 之间。'
      return false
    }
    patch.image = { ...(patch.image ?? object.image), opacity: opacity / 100 }
  }
  error.value = ''
  const selectedCell = tableEditor.value?.selectedId()
  const hasPatch = Object.keys(patch).length > 0
  applying = true
  try {
    if (hasPatch && !props.applyPatch(object.id, patch, context.revision)) {
      error.value = '对象属性未能提交。'
      return false
    }
    const acceptedRevision = context.revision + (hasPatch ? 1 : 0)
    if (!current(context, props.interactionCurrent ? acceptedRevision : context.revision)) return true
    value.body = patch.body ?? before.body
    baseline = { ...value, crop: [...value.crop] }
    if (selectedCell && patch.body?.kind === PdfObjectKind.TABLE) void nextTick(() => {
      if (current(context, acceptedRevision) && props.revision === acceptedRevision
        && props.editable && !composing.value) selectSavedTableCell(selectedCell)
    })
    return true
  } finally { applying = false }
}
function hasPendingDraft(): boolean {
  return applying || composing.value || conflicted.value || !!(draft.value && baseline && hasChanges(baseline, draft.value))
}
defineExpose({ commitDraft, hasPendingDraft })

function dividerDraft(): Draft | undefined {
  return props.object?.kind === PdfObjectKind.DIVIDER && !applying && !composing.value && !conflicted.value && props.editable
    && !blocked(PDF_COMMANDS.updateContentObject) && owner && current(owner) && owner.revision === props.revision ? draft.value : undefined
}

function updateDividerWidth(raw: unknown): void {
  const value = dividerDraft()
  if (!value || typeof raw !== 'string') return
  try {
    const patch = pdfDividerWidthPatch(value.strokeEnabled, raw)
    if (patch.stroke !== undefined) { value.strokeEnabled = !!patch.stroke; if (patch.stroke) value.stroke = annotationHex(patch.stroke) }
    if (patch.lineWidth !== undefined) value.lineWidth = patch.lineWidth
    if (patch.dividerStyle !== undefined) value.dividerStyle = patch.dividerStyle
    commitDraft()
  } catch { error.value = '请输入有效的分割线宽度。' }
}

function updateDividerColor(raw: unknown): void {
  const value = dividerDraft()
  if (!value || typeof raw !== 'string' || !annotationRgb(raw)) return
  if (!value.strokeEnabled) {
    const defaults = pdfDividerWidthPatch(false, '1')
    value.lineWidth = defaults.lineWidth!
    value.dividerStyle = defaults.dividerStyle
    value.strokeEnabled = true
  }
  value.stroke = raw
}

function resetCrop(): void {
  if (!draft.value || applying || composing.value || conflicted.value || !props.editable || blocked(PDF_COMMANDS.updateContentObject)) return
  draft.value.crop = [0, 0, 0, 0]
  commitDraft()
}
onBeforeUnmount(() => { disposed = true; focusGeneration++ })
</script>

<template>
  <aside ref="host" class="pdf-content-properties" aria-label="PDF 对象属性">
    <header><span>{{ object?.wordArt ? '艺术字' : object ? labels[object.kind] : '页面属性' }}</span><Tooltip title="关闭对象属性"><Button type="text" size="small" aria-label="关闭对象属性" :disabled="composing || blocked(actions.objectProperties)" @click="emit('close')"><template #icon><X :size="15" /></template></Button></Tooltip></header>
    <Form v-if="inspected" class="pdf-object-state" layout="vertical" @submit.prevent>
      <FormItem v-if="!object" label="本页对象" :html-for="`${fieldsId}-state`">
        <Select :id="`${fieldsId}-state`" :value="inspected.id" @update:value="value => { if (typeof value === 'string') inspectedId = value }" :options="objectOptions" size="small" aria-label="本页对象" />
      </FormItem>
      <div class="pdf-object-layer">
        <FormItem><Checkbox :checked="inspected.visible !== false" :disabled="stateDisabled" @update:checked="value => changeState('visible', value)">显示对象</Checkbox></FormItem>
        <FormItem><Checkbox :checked="!!inspected.locked" :disabled="stateDisabled" @update:checked="value => changeState('locked', value)">锁定对象</Checkbox></FormItem>
      </div>
    </Form>
    <Form v-if="object && draft" class="pdf-object-form" layout="vertical" :model="draft" :disabled="!editable" @submit.prevent="commitDraft"
      @compositionstart="composing = true" @compositionend="composing = false">
      <template v-if="draft.body">
        <PdfTableContentFields v-if="draft.body.kind === PdfObjectKind.TABLE && object.body?.kind === PdfObjectKind.TABLE" :key="'table-' + object.id" ref="tableEditor" :body="draft.body"
          :font-list="fontList"
          :font-name="draft.fontName" :font-size="draft.fontSize" :bold="draft.bold" :italic="draft.italic" :horizontal-scale="draft.horizontalScale" :char-spacing="draft.charSpacing"
          :saved-body="object.body" :selection="tableCell" :composing="composing" :editable="editable && !conflicted && !blocked(PDF_COMMANDS.updateContentObject)" :width="tableAxesSwapped ? draft.height : draft.width"
          :height="tableAxesSwapped ? draft.width : draft.height" @update="updateBody" @resize="resizeTable"
          @select="selectSavedTableCell" @reject="error = $event" @request-delete-table="requestDeleteTable" />
        <PdfStructuredContentFields v-else-if="draft.body.kind !== PdfObjectKind.TABLE" :key="'text-' + object.id" :body="draft.body" :composing="composing"
          :font-list="fontList" :font-name="draft.fontName" :font-size="draft.fontSize"
          :editable="editable && !conflicted && !blocked(PDF_COMMANDS.updateContentObject)" :bold="draft.bold" :italic="draft.italic" :horizontal-scale="draft.horizontalScale" :char-spacing="draft.charSpacing" @update="updateBody" @reject="error = $event" />
        <Divider />
      </template>
      <div class="pdf-object-number-grid">
        <FormItem v-for="entry in ([['x', '水平位置'], ['y', '垂直位置'], ['width', '宽度'], ['height', '高度']] as const)" :key="entry[0]" :label="entry[1]">
          <InputNumber :value="draft[entry[0]] == null ? null : pdfPointsToCssPx(draft[entry[0]]!)"
            :min="(entry[0] === 'width' || entry[0] === 'height') && object.kind !== PdfObjectKind.LINE ? 1 : 0" :step="1" :precision="2" suffix="px"
            :disabled="composing || conflicted || blocked(PDF_COMMANDS.updateContentObject)" :aria-label="entry[1]" size="small"
            @update:value="value => updatePointField(entry[0], value)" />
        </FormItem>
      </div>
      <FormItem label="旋转"><InputNumber v-model:value="draft.angle" :step="5" suffix="°" aria-label="对象旋转" size="small" /></FormItem>
      <div class="pdf-object-layer">
        <FormItem><Checkbox v-model:checked="draft.flipX">{{ object.kind === PdfObjectKind.LINE ? '反向斜线' : '水平翻转' }}</Checkbox></FormItem>
        <FormItem><Checkbox v-model:checked="draft.flipY">垂直翻转</Checkbox></FormItem>
      </div>

      <Divider />
      <div v-if="hasTextAndFill || draft.body?.kind === PdfObjectKind.PARAGRAPH || draft.body?.kind === PdfObjectKind.LIST" class="pdf-object-color-row">
        <FormItem><Checkbox v-model:checked="draft.fillEnabled">填充</Checkbox></FormItem>
        <FormItem><ColorPicker v-model:value="draft.fill" value-format="hex" disabled-alpha :disabled="!draft.fillEnabled" aria-label="对象填充色" size="small" /></FormItem>
      </div>
      <div v-if="object.kind !== PdfObjectKind.IMAGE" class="pdf-object-color-row">
        <FormItem v-if="object.kind !== PdfObjectKind.DIVIDER"><Checkbox v-model:checked="draft.strokeEnabled">描边</Checkbox></FormItem>
        <FormItem><ColorPicker v-if="object.kind === PdfObjectKind.DIVIDER" :value="draft.stroke" value-format="hex" disabled-alpha
          :disabled="composing || conflicted || blocked(PDF_COMMANDS.updateContentObject)" aria-label="对象描边色" size="small"
          @update:value="updateDividerColor" @changeComplete="commitDraft" />
          <ColorPicker v-else v-model:value="draft.stroke" value-format="hex" disabled-alpha :disabled="!draft.strokeEnabled" aria-label="对象描边色" size="small" /></FormItem>
      </div>
      <FormItem v-if="object.kind === PdfObjectKind.DIVIDER" label="描边" :html-for="`${fieldsId}-divider-width`"><Select :id="`${fieldsId}-divider-width`"
        :value="dividerWidthValue" :options="dividerWidthOptions" :virtual="false" size="small" aria-label="分割线描边"
        :disabled="composing || conflicted || blocked(PDF_COMMANDS.updateContentObject)" @change="updateDividerWidth" /></FormItem>
      <FormItem v-if="object.kind !== PdfObjectKind.IMAGE" label="描边宽度"><InputNumber :value="draft.lineWidth == null ? null : pdfPointsToCssPx(draft.lineWidth)"
        :min="0" :max="96" :precision="2" :step="0.5" suffix="px" :disabled="!draft.strokeEnabled || composing || conflicted || blocked(PDF_COMMANDS.updateContentObject)"
        aria-label="对象描边宽度" size="small" @update:value="value => updatePointField('lineWidth', value)" /></FormItem>

      <template v-if="object.image">
        <div class="pdf-image-source">
          <span>{{ object.image.width }} × {{ object.image.height }} px</span>
          <Tooltip title="替换图片"><Button type="text" size="small" aria-label="替换图片" :disabled="composing || blocked(actions.replaceImage)" @click="emit('replaceImage')"><template #icon><ImageUp :size="16" /></template></Button></Tooltip>
        </div>
        <Button v-if="cropAvailable !== undefined" size="small" block :disabled="composing || conflicted || !cropAvailable || blocked(actions.cropImage)" @click="emit('cropImage')">裁剪图片</Button>
        <FormItem label="不透明度">
          <InputNumber v-model:value="draft.imageOpacity" :min="0" :max="100" suffix="%" aria-label="图片不透明度" size="small" />
        </FormItem>
        <div class="pdf-object-number-grid">
          <FormItem v-for="(label, index) in cropLabels" :key="label" :label="label">
            <InputNumber v-model:value="draft.crop[index]" :min="0" :max="99.999" :step="1" suffix="%" :aria-label="label" size="small" />
          </FormItem>
        </div>
        <Button type="text" size="small" :disabled="composing || conflicted || blocked(PDF_COMMANDS.updateContentObject) || draft.crop.every(edge => edge === 0)" @click="resetCrop"><template #icon><RotateCcw :size="14" /></template>恢复整图</Button>
      </template>

      <template v-if="hasTextAndFill || draft.body">
        <Divider />
        <FormItem v-if="hasTextAndFill" label="文字"><Input.TextArea v-model:value="draft.text" :rows="4" :maxlength="65536" :aria-label="draft.wordArt ? '艺术字文字' : '对象文字'" /></FormItem>
        <PdfWordArtFields v-if="draft.wordArt" :appearance="draft.wordArt" @update="draft.wordArt = $event" />
        <FormItem label="字体" :html-for="`${fieldsId}-font`"><AutoComplete :id="`${fieldsId}-font`" v-model:value="draft.fontName" :options="fontOptions" size="small">
          <template #optionRender="{ option }"><span :style="option.data.preview">{{ option.data.label }}</span></template>
        </AutoComplete></FormItem>
        <FormItem label="字号"><PdfFontSizeField v-model:value="draft.fontSize" label="对象字号"
          :disabled="composing || conflicted || !editable || blocked(PDF_COMMANDS.updateContentObject)" /></FormItem>
        <FormItem v-if="draft.body?.kind !== PdfObjectKind.TABLE" label="文字颜色"><ColorPicker v-model:value="draft.textColor" value-format="hex" disabled-alpha aria-label="对象文字颜色" size="small" /></FormItem>
        <PdfTextSpacingFields v-if="!draft.wordArt" v-model:horizontal-scale="draft.horizontalScale" v-model:char-spacing="draft.charSpacing"
          :disabled="composing || conflicted || !editable || blocked(PDF_COMMANDS.updateContentObject)" />
        <div class="pdf-object-font-flags"><FormItem><Checkbox v-model:checked="draft.bold">粗体</Checkbox></FormItem><FormItem><Checkbox v-model:checked="draft.italic">斜体</Checkbox></FormItem><FormItem><Checkbox v-model:checked="draft.wrap">自动换行</Checkbox></FormItem></div>
        <div v-if="!draft.wordArt" class="pdf-object-font-flags"><FormItem><Checkbox v-model:checked="draft.underline">下划线</Checkbox></FormItem><FormItem><Checkbox v-model:checked="draft.strikeout">删除线</Checkbox></FormItem></div>
        <FormItem label="对齐" :html-for="`${fieldsId}-alignment`"><Select :id="`${fieldsId}-alignment`" v-model:value="draft.alignment" :options="alignmentOptions" :virtual="false" size="small" /></FormItem>
        <FormItem label="方向" :html-for="`${fieldsId}-direction`"><Select :id="`${fieldsId}-direction`" v-model:value="draft.direction" :options="directionOptions" :virtual="false" size="small" /></FormItem>
        <FormItem v-if="draft.body?.kind === PdfObjectKind.PARAGRAPH || draft.body?.kind === PdfObjectKind.LIST" label="文字适配" :html-for="`${fieldsId}-auto-fit`">
          <Select :id="`${fieldsId}-auto-fit`" v-model:value="draft.autoFit" aria-label="文字适配"
            :options="draft.body.kind === PdfObjectKind.PARAGRAPH ? paragraphFitOptions : fixedFrameOptions" :virtual="false" size="small" />
        </FormItem>
      </template>
      <Alert v-if="error" type="error" :title="error" show-icon />
      <Button v-if="conflicted" size="small" block :disabled="composing" @click="reloadDraft">重新载入属性</Button>
      <Button type="primary" size="small" block :disabled="composing || conflicted || !editable || blocked(PDF_COMMANDS.updateContentObject)" @click="commitDraft">应用属性</Button>
      <Divider />
      <div class="pdf-object-layer">
        <Tooltip title="置于顶层"><Button type="text" aria-label="置于顶层" :disabled="composing || index >= count - 1 || blocked(actions.objectFront)" @click="emit('layer', 'front')"><template #icon><ArrowUpToLine :size="16" /></template></Button></Tooltip>
        <Tooltip title="上移一层"><Button type="text" aria-label="上移一层" :disabled="composing || index >= count - 1 || blocked(actions.objectForward)" @click="emit('layer', 'forward')"><template #icon><ArrowUp :size="16" /></template></Button></Tooltip>
        <Tooltip title="下移一层"><Button type="text" aria-label="下移一层" :disabled="composing || index <= 0 || blocked(actions.objectBackward)" @click="emit('layer', 'backward')"><template #icon><ArrowDown :size="16" /></template></Button></Tooltip>
        <Tooltip title="置于底层"><Button type="text" aria-label="置于底层" :disabled="composing || index <= 0 || blocked(actions.objectBack)" @click="emit('layer', 'back')"><template #icon><ArrowDownToLine :size="16" /></template></Button></Tooltip>
        <Tooltip title="删除对象"><Button type="text" danger aria-label="删除对象" :disabled="composing || !editable || blocked(actions.removeObject)" @click="requestRemoveObject"><template #icon><Trash2 :size="16" /></template></Button></Tooltip>
      </div>
    </Form>
    <Form v-else class="pdf-object-form" layout="vertical">
      <FormItem label="页面 ID"><Input :value="page.id" readonly aria-label="页面 ID" size="small" /></FormItem>
      <FormItem label="修订版本"><Input :value="String(revision)" readonly aria-label="页面修订版本" size="small" /></FormItem>
      <div class="pdf-object-number-grid">
        <FormItem label="宽度"><Input :value="String(page.width) + ' pt'" readonly aria-label="页面宽度" size="small" /></FormItem>
        <FormItem label="高度"><Input :value="String(page.height) + ' pt'" readonly aria-label="页面高度" size="small" /></FormItem>
      </div>
      <FormItem label="旋转"><Input :value="String(page.rotation) + '°'" readonly aria-label="页面旋转" size="small" /></FormItem>
      <div class="pdf-object-layer">
        <Button size="small" :disabled="!editable || blocked(actions.insertTextBox)" @click="emit('insertText')">添加文字</Button>
        <Button size="small" :disabled="pageGeometryDisabled || blocked(actions.pageSize)" @click="emit('pageGeometry')">页面尺寸</Button>
      </div>
    </Form>
  </aside>
</template>

<style scoped>
.pdf-content-properties { flex: 0 0 clamp(205px, 24vw, 300px); min-width: 0; min-height: 0; display: flex; flex-direction: column; border-inline-start: 1px solid v-bind('token.colorBorderSecondary'); background: v-bind('token.colorBgContainer'); }
.pdf-content-properties header { display: flex; flex: 0 0 34px; align-items: center; justify-content: space-between; padding-inline: 10px 6px; border-bottom: 1px solid v-bind('token.colorBorderSecondary'); font-size: 12px; color: v-bind('token.colorTextSecondary'); }
.pdf-object-state { padding: 9px 9px 0; border-bottom: 1px solid v-bind('token.colorBorderSecondary'); }
.pdf-object-state :deep(.ant-form-item) { margin-block-end: 6px; }
.pdf-object-form { flex: 1 1 auto; padding: 9px; overflow: auto; min-height: 0; }
.pdf-object-form :deep(.ant-form-item) { margin-block-end: 9px; }
.pdf-object-form :deep(.ant-divider) { margin-block: 10px; }
.pdf-object-form :deep(.ant-input-number) { width: 100%; }
.pdf-object-number-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 5px; }
.pdf-object-color-row, .pdf-object-font-flags, .pdf-object-layer { display: flex; align-items: center; gap: 6px; flex-wrap: wrap; }
.pdf-image-source { display: flex; min-height: 30px; gap: 4px; align-items: center; justify-content: space-between; color: v-bind('token.colorTextSecondary'); }
</style>
