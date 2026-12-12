<script setup lang="ts">
import { nextTick, onBeforeUnmount, watch } from 'vue'
import { Input } from 'antdv-next'
import { conditionalOperand, type ConditionalOperandSession } from '../../features/sheet-workbench/sheet-conditional-operand.ts'

const props = defineProps<{ value: string; label: string; disabled?: boolean }>()
const emit = defineEmits<{ 'update:value': [value: string]; operand: [session?: ConditionalOperandSession] }>()
let active: HTMLInputElement | undefined, composing = false, generation = 0
function release(): void {
  generation++
  if (active) emit('operand', undefined)
  active = undefined
}
function refresh(): void {
  const input = active
  if (!input || composing || props.disabled || input.ownerDocument.activeElement !== input) return
  const text = input.value, start = input.selectionStart ?? 0, end = input.selectionEnd ?? start
  const operand = conditionalOperand(text, start, end)
  const version = ++generation
  if (!operand) { emit('operand', undefined); return }
  function current(): boolean {
    return version === generation && !props.disabled && !composing && !!input && input.isConnected && active === input
      && input.ownerDocument.activeElement === input && props.value === text && input.value === text
      && input.selectionStart === start && input.selectionEnd === end
  }
  emit('operand', { input, operand, current, accept(range) {
    if (!current()) return
    const result = operand.replace(range)
    emit('operand', undefined)
    emit('update:value', result.value)
    void nextTick(() => {
      if (active !== input || composing || input.ownerDocument.activeElement !== input || input.value !== result.value) return
      input.setSelectionRange(result.caret, result.caret)
      refresh()
    })
  } })
}
function focus(event: FocusEvent): void {
  if (event.target instanceof HTMLInputElement) { active = event.target; refresh() }
}
function beginComposition(): void { composing = true; generation++; emit('operand', undefined) }
function endComposition(): void { composing = false; void nextTick(refresh) }
function blur(): void { composing = false; release() }
watch(() => props.value, () => { if (active) void nextTick(refresh) })
watch(() => props.disabled, disabled => { if (disabled) blur() })
onBeforeUnmount(release)
</script>

<template>
  <div class="conditional-operand" @focusin="focus" @focusout="blur" @keyup="event => event.key !== 'Escape' && refresh()" @pointerup="refresh"
    @select.capture="refresh" @compositionstart.capture="beginComposition" @compositionend.capture="endComposition">
    <Input :value="value" :aria-label="label" :disabled="disabled" @update:value="value => emit('update:value', String(value ?? ''))" />
  </div>
</template>

<style scoped>
.conditional-operand { min-width: 0; }
</style>
