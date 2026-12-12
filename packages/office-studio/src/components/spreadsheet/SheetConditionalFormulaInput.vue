<script setup lang="ts">
import { nextTick, onBeforeUnmount, watch } from 'vue'
import { Input } from 'antdv-next'
import { useSheetMenuComposition } from './use-sheet-menu-composition.ts'
import { conditionalOperand, type ConditionalOperandSession } from '../../features/sheet-workbench/sheet-conditional-operand.ts'

const props = defineProps<{ value: string; label: string; disabled?: boolean }>()
const emit = defineEmits<{ 'update:value': [value: string]; operand: [session?: ConditionalOperandSession] }>()
const ime = useSheetMenuComposition()
let active: HTMLInputElement | undefined, generation = 0
function release(): void {
  generation++
  if (active) emit('operand', undefined)
  active = undefined
}
function refresh(): void {
  const input = active
  if (!input || ime.composing.value || props.disabled || input.ownerDocument.activeElement !== input) return
  const text = input.value, start = input.selectionStart ?? 0, end = input.selectionEnd ?? start
  const operand = conditionalOperand(text, start, end)
  const version = ++generation
  if (!operand) { emit('operand', undefined); return }
  function current(): boolean {
    return version === generation && !props.disabled && !ime.composing.value && !!input && input.isConnected && active === input
      && input.ownerDocument.activeElement === input && props.value === text && input.value === text
      && input.selectionStart === start && input.selectionEnd === end
  }
  emit('operand', { input, operand, current, accept(range) {
    if (!current()) return
    const accepted = ++generation
    const result = operand.replace(range)
    emit('operand', undefined)
    emit('update:value', result.value)
    void nextTick(() => {
      if (accepted !== generation || active !== input || ime.composing.value || props.disabled || !input.isConnected
        || input.ownerDocument.activeElement !== input || props.value !== result.value || input.value !== result.value) return
      input.setSelectionRange(result.caret, result.caret)
      refresh()
    })
  } })
}
function focus(event: FocusEvent): void {
  if (event.target instanceof HTMLInputElement) { active = event.target; refresh() }
}
function beginComposition(): void { ime.start(); generation++; emit('operand', undefined) }
// Parent captures compositionend first. Republish only after both guards release.
watch(ime.composing, blocked => { if (!blocked && active) void nextTick(refresh) })
function blur(): void { release(); ime.reset() }
watch(() => props.value, () => { if (active) void nextTick(refresh) })
watch(() => props.disabled, disabled => { if (disabled) blur() })
onBeforeUnmount(release)
</script>

<template>
  <div class="conditional-operand" @focusin="focus" @focusout="blur" @keyup="event => event.key !== 'Escape' && refresh()" @pointerup="refresh"
    @select.capture="refresh" @compositionstart.capture="beginComposition" @compositionend.capture="ime.end">
    <Input :value="value" :aria-label="label" :disabled="disabled" @update:value="value => emit('update:value', String(value ?? ''))" />
  </div>
</template>

<style scoped>
.conditional-operand { min-width: 0; }
</style>
