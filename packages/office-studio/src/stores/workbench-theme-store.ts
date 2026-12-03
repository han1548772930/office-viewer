import { defineStore } from 'pinia'
import { shallowRef } from 'vue'
import { defaultWorkbenchTheme, normalizeWorkbenchTheme, type WorkbenchTheme } from '../platform/workbench-theme-model'

/** Application appearance is isolated from every document's content/history. */
export const useWorkbenchThemeStore = defineStore('workbench-theme', () => {
  function immutableTheme(value: WorkbenchTheme): WorkbenchTheme {
    const next = normalizeWorkbenchTheme(value)
    for (const [name, palette] of Object.entries(next)) {
      if (name !== 'highlight') Object.freeze(palette)
    }
    for (const highlight of Object.values(next.highlight.background)) Object.freeze(highlight)
    Object.freeze(next.highlight.background); Object.freeze(next.highlight)
    return Object.freeze(next)
  }
  const currentTheme = shallowRef<WorkbenchTheme>(immutableTheme(defaultWorkbenchTheme()))
  const darkMode = shallowRef(false)
  function setTheme(value: WorkbenchTheme): void { currentTheme.value = immutableTheme(value) }
  function setDarkMode(value: boolean): void {
    if (typeof value !== 'boolean') throw new TypeError('明暗主题设置必须是布尔值。')
    darkMode.value = value
  }
  return { currentTheme, darkMode, setTheme, setDarkMode }
})
