import { onBeforeUnmount, ref } from 'vue'

/** Some IMEs dispatch the accepting Enter after compositionend in the same task. */
export function useSheetMenuComposition() {
  const composing = ref(false)
  let timer: ReturnType<typeof setTimeout> | undefined
  function reset() {
    if (timer !== undefined) clearTimeout(timer)
    timer = undefined
    composing.value = false
  }
  function start() {
    // Restart without publishing a false edge to synchronous popup/selection watchers.
    if (timer !== undefined) clearTimeout(timer)
    timer = undefined
    composing.value = true
  }
  function end() { start(); timer = setTimeout(reset, 0) }
  function blocked(event?: KeyboardEvent) { return composing.value || !!event?.isComposing || event?.keyCode === 229 }
  onBeforeUnmount(reset)
  return { composing, reset, start, end, blocked }
}
