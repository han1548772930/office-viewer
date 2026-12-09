<script setup lang="ts">
import { TextArea, theme } from 'antdv-next'
import { computed, nextTick, onMounted, ref, watch, type CSSProperties } from 'vue'
import type { PdfContentObject } from '../../api/pdf-facade.ts'
import { annotationHex } from './pdf-annotation-tools.ts'
import { pdfInlinePlacement } from './pdf-inline-record.ts'

const props = defineProps<{ object: PdfContentObject; value: string; scale: number; pageRotation: number
  width: number; height: number; bounds?: readonly number[]; textBounds?: readonly number[]; busy?: boolean; locked?: boolean; focusVersion?: number; caret?: number; recordId?: string }>()
const emit = defineEmits<{ change: [value: string]; commit: [focus: boolean]; cancel: []; composition: [active: boolean]
  split: [start: number, end: number]; navigate: [direction: 'forward' | 'backward', start: number, end: number]
  deleteBoundary: [direction: 'forward' | 'backward', start: number, end: number] }>()
const { token } = theme.useToken()
const input = ref<{ focus(options?: FocusOptions): void }>()
const host = ref<HTMLElement>()
const composing = ref(false)
const placement = computed<CSSProperties>(() => {
  const { object, pageRotation, scale } = props
  const box = pdfInlinePlacement(object, props.bounds ?? [0, 0, 1, 1], props.width, props.height, pageRotation)
  return { left: `${box.left}px`, top: `${box.top}px`, width: `${box.width}px`, height: `${box.height}px`,
    transform: `rotate(${box.angle}deg)`, outlineColor: token.value.colorPrimary,
    '--pdf-inline-size': `${Math.max(.1, scale * object.fontSize)}px`,
    '--pdf-inline-color': annotationHex(object.textColor), '--pdf-inline-fill': object.fill ? annotationHex(object.fill) : '#fff' }
})
const appearance = computed<CSSProperties>(() => {
  const { object } = props
  const body = object.body
  const block = body?.kind === 'paragraph' ? body.blocks.find(block => block.id === props.recordId)
    : body?.kind === 'list' ? body.items.find(item => item.id === props.recordId) : undefined
  const cell = body?.kind === 'table' ? body.cells.find(cell => cell.id === props.recordId) : undefined
  const padding = cell?.style?.padding ?? { top: 3, right: 3, bottom: 3, left: 3 }
  const bounds = props.bounds, textBounds = props.textBounds
  const nativeArea: CSSProperties = bounds && textBounds ? { position: 'absolute',
    left: `${(textBounds[0]! - bounds[0]!) / (bounds[2]! - bounds[0]!) * 100}%`,
    top: `${(textBounds[1]! - bounds[1]!) / (bounds[3]! - bounds[1]!) * 100}%`,
    width: `${(textBounds[2]! - textBounds[0]!) / (bounds[2]! - bounds[0]!) * 100}%`,
    height: `${(textBounds[3]! - textBounds[1]!) / (bounds[3]! - bounds[1]!) * 100}%` } : {}
  return { fontFamily: object.fontName, fontWeight: object.bold ? '700' : '400', fontStyle: object.italic ? 'italic' : 'normal',
    ...nativeArea,
    lineHeight: `${(block?.style?.lineHeight ?? object.fontSize * 1.2) * props.scale}px`,
    padding: textBounds ? '0' : props.recordId ? cell ? `${padding.top * props.scale}px ${padding.right * props.scale}px ${padding.bottom * props.scale}px ${padding.left * props.scale}px` : '0' : undefined,
    textIndent: `${(block?.style?.firstLineIndent ?? 0) * props.scale}px`,
    textDecoration: [(cell?.style?.underline ?? block?.textStyle?.underline) ? 'underline' : '',
      (cell?.style?.strikeout ?? block?.textStyle?.strikeout) ? 'line-through' : ''].filter(Boolean).join(' ') || 'none',
    textAlign: object.alignment, writingMode: object.direction === 'vertical' ? 'vertical-rl' as const : 'horizontal-tb' as const }
})

function setComposition(active: boolean): void { composing.value = active; emit('composition', active) }
function keydown(event: KeyboardEvent): void {
  if (event.isComposing || event.keyCode === 229 || composing.value) return
  if (props.busy && ['Enter', 'Tab', 'Backspace', 'Delete'].includes(event.key)) { event.preventDefault(); event.stopPropagation(); return }
  if (event.key === 'Escape') { event.preventDefault(); event.stopPropagation(); emit('cancel') }
  else if (event.key === 'Enter' && (event.ctrlKey || event.metaKey)) {
    event.preventDefault()
    event.stopPropagation()
    emit('commit', true)
  }
  else if (event.key === 'Enter' && !event.shiftKey && !event.altKey && props.object.body?.kind !== 'table' && props.recordId
    && event.target instanceof HTMLTextAreaElement) {
    event.preventDefault(); event.stopPropagation()
    emit('split', event.target.selectionStart, event.target.selectionEnd)
  } else if (event.key === 'Tab' && props.recordId && !event.altKey && !event.ctrlKey && !event.metaKey && event.target instanceof HTMLTextAreaElement) {
    event.preventDefault(); event.stopPropagation(); emit('navigate', event.shiftKey ? 'backward' : 'forward', event.target.selectionStart, event.target.selectionEnd)
  } else if ((event.key === 'Backspace' || event.key === 'Delete') && props.recordId && props.object.body?.kind !== 'table'
    && !event.altKey && !event.ctrlKey && !event.metaKey && !event.shiftKey && event.target instanceof HTMLTextAreaElement) {
    const start = event.target.selectionStart, end = event.target.selectionEnd
    if (start === end && (event.key === 'Backspace' ? start === 0 : end === props.value.length)) {
      event.preventDefault(); event.stopPropagation()
      emit('deleteBoundary', event.key === 'Backspace' ? 'backward' : 'forward', start, end)
    }
  }
}
function focusInput(): void {
  const id = props.recordId, version = props.focusVersion
  void nextTick(() => {
    if (!host.value?.isConnected || id !== props.recordId || version !== props.focusVersion || composing.value) return
    input.value?.focus({ preventScroll: true })
    const element = host.value.querySelector('textarea')
    if (element && props.caret !== undefined) element.setSelectionRange(props.caret, props.caret)
  })
}
onMounted(focusInput)
watch(() => props.focusVersion, focusInput)
</script>

<template>
  <div ref="host" class="pdf-inline-text" :style="placement" :data-pdf-record-id="recordId" :aria-busy="busy" @pointerdown.stop @pointermove.stop @dblclick.stop @keydown="keydown">
    <TextArea ref="input" aria-label="编辑页内文字" :value="value" :style="appearance" :dir="object.direction === 'rtl' ? 'rtl' : 'ltr'"
      :wrap="object.wrap ? 'soft' : 'off'" :maxlength="65536" :readonly="busy || locked && !composing" :change-on-composing="false" @update:value="emit('change', $event)"
      @compositionstart="setComposition(true)" @compositionend="setComposition(false)" @blur="emit('commit', false)" />
  </div>
</template>

<style scoped>
.pdf-inline-text { position: absolute; z-index: 3; outline: 1px solid; min-width: 1px; min-height: 1px; cursor: text; background: var(--pdf-inline-fill); }
.pdf-inline-text :deep(textarea) {
  display: block; width: 100%; height: 100%; min-height: 0; padding: 2px; resize: none;
  font-size: var(--pdf-inline-size); color: var(--pdf-inline-color); background: var(--pdf-inline-fill);
  border: 0; border-radius: 0; box-shadow: none;
}
</style>
