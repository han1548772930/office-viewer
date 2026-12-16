<script setup lang="ts">
import { ref, useId } from 'vue'
import { Alert, Button, Checkbox, Drawer, Form, FormItem, InputNumber, Space } from 'antdv-next'
import type { SheetDrawingAffineGeometry } from '../../domain/sheet-drawings.ts'
import { DRAWING_ALIGN_MENU, DRAWING_ARRANGE_MENU, DRAWING_GROUP_MENU } from '../../features/drawing-groups/index.ts'
import { sheetDrawingPanelFrame, sheetDrawingPanelValues, type SheetDrawingPanelField } from '../../features/sheet-drawings/sheet-drawing-panel.ts'
import type { SheetDrawingUiSession } from '../../features/sheet-drawings/sheet-drawing-ui-session.ts'

const props = defineProps<{ session: SheetDrawingUiSession; frame: SheetDrawingAffineGeometry; transformable: boolean;
  canGroup: boolean; canUngroup: boolean; resizeWidth: boolean; resizeHeight: boolean; keepRatio: boolean; ratioRequired: boolean; error?: string }>()
const emit = defineEmits<{
  close: [origin: SheetDrawingUiSession]
  action: [origin: SheetDrawingUiSession, key: string]
  transform: [origin: SheetDrawingUiSession, frame: SheetDrawingAffineGeometry]
  ratio: [origin: SheetDrawingUiSession, value: boolean]
}>()
// Each instance owns a single immutable selection and revision, including pending blur events.
const origin = props.session, frame = props.frame, prefix = useId()
const fields = { width: '宽度', height: '高度', left: '水平位置', top: '垂直位置', angle: '旋转' } as const
const draft = ref(sheetDrawingPanelValues(frame)), message = ref('')
const composing = ref(false)
let dirty: SheetDrawingPanelField | undefined
function edit(field: SheetDrawingPanelField, value: number | string | null) {
  dirty = field
  draft.value[field] = typeof value === 'number' ? value : NaN
}
function commit(field: SheetDrawingPanelField) {
  if (dirty !== field || composing.value || !origin.current() || !props.transformable) return
  dirty = undefined
  try {
    const updated = sheetDrawingPanelFrame(frame, field, draft.value[field], props.keepRatio)
    message.value = ''
    if (updated !== frame) emit('transform', origin, updated)
  } catch (reason) { message.value = reason instanceof Error ? reason.message : '无法更新绘图变换。' }
  draft.value = sheetDrawingPanelValues(frame)
}
function keydown(event: KeyboardEvent) {
  if (event.isComposing || composing.value || event.keyCode === 229) { event.stopPropagation(); return }
  if (event.key === 'Escape') { dirty = undefined; emit('close', origin) }
  else if (event.key === 'Enter' && dirty) { event.preventDefault(); commit(dirty) }
}
</script>
<template>
  <Drawer open title="绘图属性" :mask="false" :size="370" @close="emit('close', origin)">
    <Form layout="vertical" @keydown.capture="keydown" @keydown.stop @submit.prevent @pointerdown.stop
      @compositionstart="composing = true" @compositionend="composing = false">
      <Alert v-if="message || error" type="error" :message="message || error" show-icon />
      <FormItem label="排列"><Space wrap>
        <Button v-for="item in DRAWING_ARRANGE_MENU.items" :key="item.action" @click="emit('action', origin, 'arrange:' + item.action)">{{ item.label }}</Button>
      </Space></FormItem>
      <template v-if="origin.selection.length === 1">
        <FormItem v-for="(label, field) in fields" :key="field" :label="label" :html-for="prefix + field">
          <InputNumber :id="prefix + field" :value="Number.isFinite(draft[field]) ? draft[field] : null" :precision="1"
            :disabled="!transformable || field === 'width' && !resizeWidth || field === 'height' && !resizeHeight"
            :min="field === 'width' || field === 'height' ? 20 : field === 'angle' ? -360 : undefined" :max="field === 'angle' ? 360 : undefined"
            @change="value => edit(field, value)" @blur="commit(field)" />
        </FormItem>
        <FormItem><Checkbox :checked="keepRatio" :disabled="!transformable || ratioRequired || !resizeWidth || !resizeHeight"
          @change="event => emit('ratio', origin, event.target.checked)">锁定纵横比</Checkbox></FormItem>
      </template>
      <FormItem v-else label="对齐"><Space wrap>
        <Button v-for="item in DRAWING_ALIGN_MENU.items" :key="item.alignType" :disabled="!transformable"
          @click="emit('action', origin, 'align:' + item.alignType)">{{ item.label }}</Button>
      </Space></FormItem>
      <FormItem label="组合"><Space>
        <Button v-for="item in DRAWING_GROUP_MENU.items" :key="item.action" :disabled="item.action === 'group' ? !canGroup : !canUngroup"
          @click="emit('action', origin, item.contentCommandId)">{{ item.label }}</Button>
      </Space></FormItem>
    </Form>
  </Drawer>
</template>
