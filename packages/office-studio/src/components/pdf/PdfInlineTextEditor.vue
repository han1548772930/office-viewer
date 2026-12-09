<script setup lang="ts">
import { TextArea, theme } from 'antdv-next'
import { computed, nextTick, onMounted, ref, type CSSProperties } from 'vue'
import type { PdfContentObject } from '../../api/pdf-facade.ts'
import { annotationHex } from './pdf-annotation-tools.ts'

const props = defineProps<{ object: PdfContentObject; value: string; scale: number; pageRotation: number }>()
const emit = defineEmits<{ change: [value: string]; commit: [focus: boolean]; cancel: []; composition: [active: boolean] }>()
const { token } = theme.useToken()
const input = ref<{ focus(options?: FocusOptions): void }>()
let composing = false
const placement = computed<CSSProperties>(() => {
  const { object, pageRotation, scale } = props
  const [left, top, right, bottom] = object.bounds
  const orientation = (pageRotation - object.basisRotation + 360) % 360
  return { left: `${left * 100}%`, top: `${top * 100}%`, width: `${(right - left) * 100}%`, height: `${(bottom - top) * 100}%`,
    transform: `rotate(${object.angle}deg)`, outlineColor: token.value.colorPrimary,
    '--pdf-inline-rotation': `${orientation}deg`, '--pdf-inline-size': `${Math.max(8, scale * object.fontSize)}px`,
    '--pdf-inline-color': annotationHex(object.textColor), '--pdf-inline-fill': object.fill ? annotationHex(object.fill) : '#fff' }
})
const appearance = computed<CSSProperties>(() => {
  const { object } = props
  return { fontFamily: object.fontName, fontWeight: object.bold ? '700' : '400', fontStyle: object.italic ? 'italic' : 'normal',
    textAlign: object.alignment, writingMode: object.direction === 'vertical' ? 'vertical-rl' as const : 'horizontal-tb' as const }
})

function setComposition(active: boolean): void { composing = active; emit('composition', active) }
function keydown(event: KeyboardEvent): void {
  if (event.isComposing || event.keyCode === 229 || composing) return
  if (event.key === 'Escape') { event.preventDefault(); event.stopPropagation(); emit('cancel') }
  else if (event.key === 'Enter' && (event.ctrlKey || event.metaKey)) {
    event.preventDefault()
    event.stopPropagation()
    emit('commit', true)
  }
}
onMounted(() => { void nextTick(() => input.value?.focus({ preventScroll: true })) })
</script>

<template>
  <div class="pdf-inline-text" :style="placement" @pointerdown.stop @pointermove.stop @dblclick.stop @keydown="keydown">
    <TextArea ref="input" aria-label="编辑页内文字" :value="value" :style="appearance" :dir="object.direction === 'rtl' ? 'rtl' : 'ltr'"
      :wrap="object.wrap ? 'soft' : 'off'" :maxlength="65536" @update:value="emit('change', $event)"
      @compositionstart="setComposition(true)" @compositionend="setComposition(false)" @blur="emit('commit', false)" />
  </div>
</template>

<style scoped>
.pdf-inline-text { position: absolute; z-index: 3; outline: 1px solid; min-width: 1px; min-height: 1px; cursor: text; }
.pdf-inline-text :deep(textarea) {
  display: block; width: 100%; height: 100%; min-height: 0; padding: 2px; resize: none;
  font-size: var(--pdf-inline-size); color: var(--pdf-inline-color); background: var(--pdf-inline-fill);
  border: 0; border-radius: 0; box-shadow: none; transform: rotate(var(--pdf-inline-rotation));
}
</style>
