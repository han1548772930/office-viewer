import { getCurrentInstance, onDeactivated, onScopeDispose, ref, watch } from 'vue'

export function useSheetNotePreview(selection: () => string | undefined, hover: () => string | undefined,
  available: (address: string) => boolean) {
  const selected = ref<string>(), temporary = ref<string>()
  let timer: ReturnType<typeof setTimeout> | undefined
  function clearHover() {
    if (timer !== undefined) clearTimeout(timer)
    timer = undefined
    temporary.value = undefined
  }
  function reset() { clearHover(); selected.value = undefined }
  watch(selection, key => {
    clearHover()
    selected.value = key && available(key) ? key : undefined
  }, { flush: 'post' })
  watch(hover, key => {
    clearHover()
    if (!key || !available(key)) return
    timer = setTimeout(() => {
      timer = undefined
      if (hover() === key && available(key)) temporary.value = key
    }, 100)
  }, { flush: 'sync' })
  watch(() => selected.value && available(selected.value), valid => { if (!valid) selected.value = undefined }, { flush: 'sync' })
  watch(() => temporary.value && available(temporary.value), valid => { if (!valid) clearHover() }, { flush: 'sync' })
  if (getCurrentInstance()) onDeactivated(reset)
  onScopeDispose(reset)
  return { selected, temporary, clearHover, reset }
}
