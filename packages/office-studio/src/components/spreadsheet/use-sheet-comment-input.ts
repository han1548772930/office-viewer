import { computed, nextTick, ref } from 'vue'
import { useSheetMenuComposition } from './use-sheet-menu-composition'

/** Ant owns the input. Only selection, composition and focus need its underlying textarea. */
export function useSheetCommentInput(writable: () => boolean) {
  const field = ref<HTMLElement>()
  const input = useSheetMenuComposition()
  const session = ref(0), submitting = ref(false)
  const busy = computed(() => input.composing.value || submitting.value)
  function reset(): void {
    session.value++
    input.reset()
    submitting.value = false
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
    if (!writable() || !field.value?.contains(event.target as Node)) return
    if (event.type === 'compositionstart') input.start()
    else input.end()
  }
  function keydown(event: KeyboardEvent): void {
    if (input.blocked(event)) event.stopPropagation()
  }
  return { field, session, busy, reset, focus, submit, composition, keydown }
}
