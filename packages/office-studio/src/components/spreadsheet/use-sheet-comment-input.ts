import { computed, nextTick, ref } from 'vue'

/** Ant owns the input. Only selection, composition and focus need its underlying textarea. */
export function useSheetCommentInput(writable: () => boolean) {
  const field = ref<HTMLElement>()
  const session = ref(0), composing = ref(false), submitting = ref(false)
  const busy = computed(() => composing.value || submitting.value)
  function reset(): void {
    session.value++
    composing.value = submitting.value = false
  }
  function focus(caret?: number): void {
    const current = session.value
    void nextTick(() => {
      const area = field.value?.querySelector('textarea')
      if (!area?.isConnected || current !== session.value || !writable() || busy.value) return
      area.focus({ preventScroll: true })
      const position = caret ?? area.value.length
      area.setSelectionRange(position, position)
    })
  }
  function submit(send: () => void): void {
    if (busy.value) return
    const current = session.value
    submitting.value = true
    try { send() } finally {
      void nextTick(() => { if (session.value === current) submitting.value = false })
    }
  }
  function composition(event: CompositionEvent): void {
    if (field.value?.contains(event.target as Node)) composing.value = event.type === 'compositionstart'
  }
  function keydown(event: KeyboardEvent): void {
    if (composing.value || event.isComposing || event.keyCode === 229) event.stopPropagation()
  }
  return { field, session, busy, reset, focus, submit, composition, keydown }
}
