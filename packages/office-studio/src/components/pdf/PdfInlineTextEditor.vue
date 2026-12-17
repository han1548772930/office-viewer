<script setup lang="ts">
import { PdfObjectKind } from '../../features/pdf/pdf-kinds.ts'
import { TextArea, theme } from 'antdv-next'
import { computed, nextTick, onBeforeUnmount, onMounted, ref, shallowRef, watch, type CSSProperties } from 'vue'
import type { PdfContentObject } from '../../api/pdf-facade.ts'
import type { PdfContentRecordLayout } from '../../features/pdf/pdf-native-client.ts'
import type { RenderSurface } from '../../rendering/contracts.ts'
import { createRenderSurface } from '../../rendering/createRenderSurface.ts'
import { interactionTint } from '../../rendering/interaction-colors.ts'
import { annotationHex } from './pdf-annotation-tools.ts'
import { pdfInlineLineHeight, pdfInlinePlacement } from './pdf-inline-record.ts'
import { hitPdfInlineCanvas, movePdfInlineCanvasCaret, pdfInlineCanvasCaret, pdfInlineCanvasGeometry,
  pdfInlineCanvasScene, pdfInlineLocalPoint, pdfInlineWord, type PdfInlineCaret } from './pdf-inline-canvas.ts'

const props = defineProps<{ object: PdfContentObject; value: string; scale: number; pageRotation: number
  width: number; height: number; transparentBacking?: boolean; bounds?: readonly number[]; textBounds?: readonly number[]; layout?: PdfContentRecordLayout; layoutCurrent?: boolean
  busy?: boolean; locked?: boolean; focusVersion?: number; caret?: number; recordId?: string; editorOwner?: string; isShortcutEnabled?: () => boolean }>()
const emit = defineEmits<{ change: [value: string, inputType?: string]; commit: [focus: boolean]; cancel: []; composition: [active: boolean]
  selection: [start: number, end: number]
  format: [kind: 'bold' | 'italic']
  split: [start: number, end: number]; navigate: [direction: 'forward' | 'backward', start: number, end: number]
  deleteBoundary: [direction: 'forward' | 'backward', start: number, end: number] }>()
const { token } = theme.useToken()
const host = ref<HTMLElement>()
const canvasHost = ref<HTMLElement>()
const surface = shallowRef<RenderSurface>()
const composing = ref(false)
const focused = ref(false)
const caretVisible = ref(true)
const selection = shallowRef({ start: 0, end: 0, backward: false })
const activeCaret = shallowRef<PdfInlineCaret>()
let active = true
let renderFrame: number | undefined
let blinkTimer: ReturnType<typeof setInterval> | undefined
let emittedSelection: { recordId?: string; start: number; end: number } | undefined
let retainedRibbonFocus = false
let pointerOwner: Element | undefined
let pointerOwnerTimer: ReturnType<typeof setTimeout> | undefined
let inputType: string | undefined
let preferredAxis: number | undefined
let press: { pointerId: number; anchor: number; recordId: string | undefined; value: string } | undefined
const frame = computed(() => pdfInlinePlacement(props.object, props.bounds ?? [0, 0, 1, 1], props.width, props.height, props.pageRotation))
const geometry = computed(() => pdfInlineCanvasGeometry(props.layout, frame.value.width, frame.value.height, props.object.direction))
// Pending glyphs describe the previous value. Keep Ant's current text and
// native selection visible until the layout for this exact draft is ready.
const canvasMode = computed(() => !!props.layoutCurrent && !!geometry.value && !!surface.value && !composing.value && !props.busy)
const placement = computed<CSSProperties>(() => {
  const { object, scale } = props
  const box = frame.value
  return { left: `${box.left}px`, top: `${box.top}px`, width: `${box.width}px`, height: `${box.height}px`,
    transform: `rotate(${box.angle}deg) scale(${object.flipX ? -1 : 1}, ${object.flipY ? -1 : 1})`,
    '--pdf-inline-size': `${Math.max(.1, scale * object.fontSize)}px`,
    '--pdf-inline-color': annotationHex(object.textColor), '--pdf-inline-fill': props.transparentBacking ? 'transparent' : object.fill ? annotationHex(object.fill) : '#fff' }
})
const appearance = computed<CSSProperties>(() => {
  const { object } = props
  const body = object.body
  const block = body?.kind === PdfObjectKind.PARAGRAPH ? body.blocks.find(block => block.id === props.recordId)
    : body?.kind === PdfObjectKind.LIST ? body.items.find(item => item.id === props.recordId) : undefined
  const cell = body?.kind === PdfObjectKind.TABLE ? body.cells.find(cell => cell.id === props.recordId) : undefined
  const padding = cell?.style?.padding ?? (body?.kind === PdfObjectKind.TABLE ? body.defaultCellStyle?.padding : undefined) ?? { top: 3, right: 3, bottom: 3, left: 3 }
  const bounds = props.bounds, textBounds = props.textBounds
  const nativeArea: CSSProperties = bounds && textBounds ? { position: 'absolute',
    left: `${(textBounds[0]! - bounds[0]!) / (bounds[2]! - bounds[0]!) * 100}%`,
    top: `${(textBounds[1]! - bounds[1]!) / (bounds[3]! - bounds[1]!) * 100}%`,
    width: `${(textBounds[2]! - textBounds[0]!) / (bounds[2]! - bounds[0]!) * 100}%`,
    height: `${(textBounds[3]! - textBounds[1]!) / (bounds[3]! - bounds[1]!) * 100}%` } : {}
  return { fontFamily: object.fontName, fontWeight: object.bold ? '700' : '400', fontStyle: object.italic ? 'italic' : 'normal',
    ...nativeArea,
    lineHeight: `${pdfInlineLineHeight(object, props.recordId, props.scale)}px`,
    padding: textBounds ? '0' : props.recordId ? cell ? `${padding.top * props.scale}px ${padding.right * props.scale}px ${padding.bottom * props.scale}px ${padding.left * props.scale}px` : '0' : `${Math.min(.18 * object.fontSize * props.scale, frame.value.width / 4, frame.value.height / 4)}px`,
    textIndent: `${(block?.style?.firstLineIndent ?? 0) * props.scale}px`,
    textDecoration: [object.underline ? 'underline' : '', object.strikeout ? 'line-through' : ''].filter(Boolean).join(' ') || 'none',
    textAlign: object.alignment, writingMode: object.direction === 'vertical' ? 'vertical-rl' as const : 'horizontal-tb' as const }
})

function element(): HTMLTextAreaElement | null { return host.value?.querySelector('textarea') ?? null }
function captureSelection(): void {
  const target = element()
  // Ant may still hold a rejected value until its controlled-value microtask.
  // Never send that value's range back into the retained document draft.
  if (!target || target.value !== props.value) return
  const backward = target.selectionDirection === 'backward', previous = selection.value
  if (previous.start !== target.selectionStart || previous.end !== target.selectionEnd || previous.backward !== backward) {
    selection.value = { start: target.selectionStart, end: target.selectionEnd, backward }
  }
  caretVisible.value = true
  const offset = selection.value.backward ? selection.value.start : selection.value.end
  if (activeCaret.value?.offset !== offset) activeCaret.value = undefined
  focused.value = target === target.ownerDocument.activeElement
  if (!composing.value && (!emittedSelection || emittedSelection.recordId !== props.recordId
    || emittedSelection.start !== target.selectionStart || emittedSelection.end !== target.selectionEnd)) {
    emittedSelection = { recordId: props.recordId, start: target.selectionStart, end: target.selectionEnd }
    emit('selection', target.selectionStart, target.selectionEnd)
  }
}
function select(anchor: number, caret: PdfInlineCaret): void {
  const target = element()
  if (!target || composing.value) return
  target.focus({ preventScroll: true })
  target.setSelectionRange(Math.min(anchor, caret.offset), Math.max(anchor, caret.offset), anchor > caret.offset ? 'backward' : 'forward')
  activeCaret.value = caret
  captureSelection()
}
function clearPress(): void {
  const id = press?.pointerId
  press = undefined
  if (id !== undefined && host.value?.hasPointerCapture(id)) host.value.releasePointerCapture(id)
}
function pointerHit(event: MouseEvent): PdfInlineCaret | undefined {
  if (!geometry.value || !host.value || !props.layoutCurrent) return undefined
  const rect = host.value.getBoundingClientRect(), box = frame.value
  const point = pdfInlineLocalPoint(event.clientX, event.clientY, rect.left + rect.width / 2, rect.top + rect.height / 2, box.width, box.height, box.angle, props.object.flipX, props.object.flipY)
  return hitPdfInlineCanvas(geometry.value, point.x, point.y)
}
function pointerDown(event: PointerEvent): void {
  if (!canvasMode.value || event.button !== 0) return
  event.preventDefault()
  if (props.busy || !props.layoutCurrent) return
  const hit = pointerHit(event)
  if (!hit) return
  clearPress(); preferredAxis = undefined
  const current = selection.value
  const anchor = event.shiftKey ? current.backward ? current.end : current.start : hit.offset
  select(anchor, hit)
  press = { pointerId: event.pointerId, anchor, recordId: props.recordId, value: props.value }
  host.value?.setPointerCapture(event.pointerId)
}
function pointerMove(event: PointerEvent): void {
  if (!press || event.pointerId !== press.pointerId) return
  if (press.recordId !== props.recordId || press.value !== props.value || !props.layoutCurrent || props.busy || composing.value) { clearPress(); return }
  const hit = pointerHit(event)
  if (hit) select(press.anchor, hit)
}
function doubleClick(event: MouseEvent): void {
  if (!canvasMode.value) return
  event.preventDefault()
  const hit = pointerHit(event), native = geometry.value
  if (!hit || !native || props.busy) return
  const word = pdfInlineWord(props.value, Math.min(hit.offset, Math.max(0, props.value.length - 1)))
  const caret = pdfInlineCanvasCaret(native, word.end) ?? { ...hit, offset: word.end }
  select(word.start, caret)
}
function beforeInput(event: InputEvent): void { captureSelection(); inputType = event.inputType }
function change(value: string): void {
  clearPress(); preferredAxis = undefined; activeCaret.value = undefined
  const type = inputType; inputType = undefined
  emit('change', value, type); void nextTick(captureSelection)
}
function setComposition(value: boolean): void { clearPress(); composing.value = value; emit('composition', value); void nextTick(captureSelection) }
function editorRelated(target: Element | null | undefined): boolean {
  if (!target || !props.editorOwner) return false
  if (target.closest('[data-ribbon-editor-owner]')?.getAttribute('data-ribbon-editor-owner') === props.editorOwner) return true
  const popup = target.closest('.ant-select-dropdown, .ant-popover, .ant-dropdown, .ant-color-picker, .ant-picker-dropdown')
  return [...(popup?.querySelectorAll('[data-ribbon-editor-owner]') ?? [])]
    .some(element => element.getAttribute('data-ribbon-editor-owner') === props.editorOwner)
}
function documentPointerDown(event: PointerEvent): void {
  const target = event.target instanceof Element ? event.target : undefined
  pointerOwner = editorRelated(target) ? target : undefined
  if (host.value?.contains(target ?? null)) return
  if (pointerOwner) {
    retainedRibbonFocus = true
    if (pointerOwnerTimer !== undefined) clearTimeout(pointerOwnerTimer)
    pointerOwnerTimer = setTimeout(() => { if (pointerOwner === target) pointerOwner = undefined; pointerOwnerTimer = undefined }, 0)
    return
  }
  if (retainedRibbonFocus) emit('commit', false)
}
function documentFocusIn(event: FocusEvent): void {
  const target = event.target instanceof Element ? event.target : undefined
  if (host.value?.contains(target ?? null)) { retainedRibbonFocus = false; pointerOwner = undefined; return }
  if (editorRelated(target)) { retainedRibbonFocus = true; return }
  if (retainedRibbonFocus) emit('commit', false)
}
function blur(event: FocusEvent): void {
  captureSelection(); focused.value = false; clearPress()
  const next = event.relatedTarget instanceof Element ? event.relatedTarget : pointerOwner
  pointerOwner = undefined
  if (editorRelated(next)) { retainedRibbonFocus = true; return }
  const id = props.recordId, version = props.focusVersion, owner = props.editorOwner
  void nextTick(() => {
    if (!active || id !== props.recordId || version !== props.focusVersion || owner !== props.editorOwner || composing.value) return
    const target = host.value?.ownerDocument.activeElement
    if (host.value?.contains(target ?? null)) return
    if (editorRelated(target)) { retainedRibbonFocus = true; return }
    emit('commit', false)
  })
}
function keydown(event: KeyboardEvent): void {
  if (event.defaultPrevented || event.isComposing || event.keyCode === 229 || composing.value || event.ctrlKey && event.metaKey) return
  if ((event.ctrlKey || event.metaKey) && !event.altKey && !event.shiftKey && ['b', 'i'].includes(event.key.toLowerCase())) {
    if (props.isShortcutEnabled?.() === false) return
    event.preventDefault(); event.stopPropagation()
    if (props.busy || props.locked) return
    captureSelection()
    emit('format', event.key.toLowerCase() === 'b' ? 'bold' : 'italic')
    return
  }
  if (canvasMode.value && !event.altKey && !event.ctrlKey && !event.metaKey
    && ['ArrowLeft', 'ArrowRight', 'ArrowUp', 'ArrowDown', 'Home', 'End'].includes(event.key)) {
    event.preventDefault(); event.stopPropagation()
    if (!props.layoutCurrent || props.busy || !geometry.value) return
    captureSelection()
    const range = selection.value, offset = range.backward ? range.start : range.end
    const inlineArrow = geometry.value.vertical ? event.key === 'ArrowUp' || event.key === 'ArrowDown' : event.key === 'ArrowLeft' || event.key === 'ArrowRight'
    if (!event.shiftKey && range.start !== range.end && inlineArrow) {
      const forward = (event.key === 'ArrowRight' || event.key === 'ArrowDown') !== geometry.value.rtl
      const edge = pdfInlineCanvasCaret(geometry.value, forward ? range.end : range.start)
      if (edge) select(edge.offset, edge)
      preferredAxis = undefined
      return
    }
    const caret = pdfInlineCanvasCaret(geometry.value, offset, activeCaret.value)
    if (!caret) return
    const next = movePdfInlineCanvasCaret(geometry.value, caret, event.key, preferredAxis)
    if (next) {
      preferredAxis = next.preferred
      select(event.shiftKey ? range.backward ? range.end : range.start : next.caret.offset, next.caret)
    }
    return
  }
  preferredAxis = undefined
  if (props.busy && ['Enter', 'Tab', 'Backspace', 'Delete'].includes(event.key)) { event.preventDefault(); event.stopPropagation(); return }
  if (event.key === 'Escape') { event.preventDefault(); event.stopPropagation(); emit('cancel') }
  else if (event.key === 'Enter' && (event.ctrlKey || event.metaKey) && !event.shiftKey && !event.altKey) {
    event.preventDefault()
    event.stopPropagation()
    emit('commit', true)
  }
  else if (event.key === 'Enter' && !event.ctrlKey && !event.metaKey && !event.shiftKey && !event.altKey && props.object.body?.kind !== PdfObjectKind.TABLE && props.recordId
    && event.target instanceof HTMLTextAreaElement) {
    event.preventDefault(); event.stopPropagation()
    emit('split', event.target.selectionStart, event.target.selectionEnd)
  } else if (event.key === 'Tab' && props.recordId && !event.altKey && !event.ctrlKey && !event.metaKey && event.target instanceof HTMLTextAreaElement) {
    event.preventDefault(); event.stopPropagation(); emit('navigate', event.shiftKey ? 'backward' : 'forward', event.target.selectionStart, event.target.selectionEnd)
  } else if ((event.key === 'Backspace' || event.key === 'Delete') && props.recordId && props.object.body?.kind !== PdfObjectKind.TABLE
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
    // Ant TextArea's exposed focus() discards options; the existing input bridge
    // keeps viewport scroll stable when a record transition restores focus.
    const target = element()
    target?.focus({ preventScroll: true })
    if (target && props.caret !== undefined) target.setSelectionRange(props.caret, props.caret)
    captureSelection()
  })
}
function render(): void {
  const native = geometry.value, target = surface.value
  if (!active || !canvasMode.value || !target || !native) return
  const range = selection.value, offset = range.backward ? range.start : range.end
  target.resize(native.width, native.height)
  target.render(pdfInlineCanvasScene(native, props.scale, { start: props.layoutCurrent ? range.start : 0, end: props.layoutCurrent ? range.end : 0,
    caret: pdfInlineCanvasCaret(native, offset, activeCaret.value), visible: focused.value && caretVisible.value && !!props.layoutCurrent && !props.busy },
  { background: props.transparentBacking ? 'transparent' : props.object.fill ? annotationHex(props.object.fill) : '#fff',
    selection: interactionTint(token.value.colorPrimary, .24), caret: token.value.colorText }))
}
function scheduleRender(): void {
  if (renderFrame !== undefined || !active || !canvasMode.value) return
  renderFrame = requestAnimationFrame(() => { renderFrame = undefined; render() })
}
onMounted(() => {
  const ownerDocument = host.value?.ownerDocument
  ownerDocument?.addEventListener('pointerdown', documentPointerDown, true)
  ownerDocument?.addEventListener('focusin', documentFocusIn, true)
  focusInput()
  blinkTimer = setInterval(() => { if (focused.value && canvasMode.value) caretVisible.value = !caretVisible.value }, 500)
  const target = canvasHost.value
  if (target) void createRenderSurface(target, { preferredBackend: 'webgpu' }).then(created => {
    if (!active) { created.dispose(); return }
    surface.value = created; scheduleRender()
  }).catch(() => { if (active) surface.value = undefined })
})
watch(() => props.focusVersion, focusInput)
watch([geometry, selection, activeCaret, focused, caretVisible, canvasMode, () => props.scale, () => props.object.fill, token], scheduleRender, { flush: 'post' })
watch([() => props.recordId, () => props.value, composing, () => props.busy], clearPress)
watch(() => props.recordId, () => { inputType = undefined })
watch(() => props.editorOwner, () => { retainedRibbonFocus = false; pointerOwner = undefined })
onBeforeUnmount(() => {
  active = false; clearPress(); if (blinkTimer !== undefined) clearInterval(blinkTimer)
  if (renderFrame !== undefined) cancelAnimationFrame(renderFrame)
  if (pointerOwnerTimer !== undefined) clearTimeout(pointerOwnerTimer)
  const ownerDocument = host.value?.ownerDocument
  ownerDocument?.removeEventListener('pointerdown', documentPointerDown, true)
  ownerDocument?.removeEventListener('focusin', documentFocusIn, true)
  surface.value?.dispose(); surface.value = undefined
})
</script>

<template>
  <div ref="host" class="pdf-inline-text" :class="{ 'pdf-inline-canvas': canvasMode }" :style="placement" :data-pdf-record-id="recordId" :data-pdf-layout-current="layoutCurrent" :aria-busy="busy"
    @pointerdown.stop="pointerDown" @pointermove.stop="pointerMove" @pointerup.stop="clearPress" @pointercancel.stop="clearPress" @lostpointercapture="clearPress"
    @dblclick.stop="doubleClick" @keydown="keydown" @keyup="captureSelection" @select.capture="captureSelection" @beforeinput.capture="beforeInput">
    <div ref="canvasHost" class="pdf-inline-canvas-host" :style="{ visibility: canvasMode ? 'visible' : 'hidden' }" aria-hidden="true" />
    <TextArea aria-label="编辑页内文字" :value="value" :style="appearance" :dir="object.direction === 'rtl' ? 'rtl' : 'ltr'"
      :wrap="object.wrap ? 'soft' : 'off'" :maxlength="65536" :readonly="busy || locked && !composing" :change-on-composing="false" @update:value="value => change(String(value ?? ''))"
      @compositionstart="setComposition(true)" @compositionend="setComposition(false)" @focus="captureSelection" @blur="blur" />
  </div>
</template>

<style scoped>
.pdf-inline-text { position: absolute; z-index: 3; min-width: 1px; min-height: 1px; cursor: text; background: var(--pdf-inline-fill); }
.pdf-inline-canvas-host { position: absolute; inset: 0; overflow: hidden; pointer-events: none; }
.pdf-inline-text :deep(textarea) {
  display: block; box-sizing: border-box; width: 100%; height: 100%; min-height: 0; padding: 2px; resize: none;
  overflow: hidden; scrollbar-width: none;
  font-size: var(--pdf-inline-size); color: var(--pdf-inline-color); background: var(--pdf-inline-fill);
  border: 0; border-radius: 0; box-shadow: none; outline: none;
}
.pdf-inline-canvas :deep(textarea) { color: transparent; caret-color: transparent; background: transparent; -webkit-text-fill-color: transparent; }
.pdf-inline-canvas :deep(textarea::selection) { color: transparent; background: transparent; }
</style>
