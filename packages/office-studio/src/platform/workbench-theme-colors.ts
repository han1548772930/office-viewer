import { computed, inject, type ComputedRef, type InjectionKey, type Ref } from 'vue'
import { interactionTint } from '../rendering/interaction-colors'
import { WORKBENCH_THEME_PALETTES, type WorkbenchTheme } from './workbench-theme-model'

export const WorkbenchThemeKey: InjectionKey<Readonly<Ref<WorkbenchTheme | undefined>>> = Symbol('office-workbench-theme')

/** Preserve authored token names. Resolve their actual CSS values only at the
 * render boundary, including the public loop and highlight palettes. */
export function workbenchThemeColorTokens(value: WorkbenchTheme): Readonly<Record<string, string>> {
  const colors: Record<string, string> = {}
  for (const palette of WORKBENCH_THEME_PALETTES) {
    for (const [shade, color] of Object.entries(value[palette])) colors[`${palette}.${shade}`] = color
  }
  const resolve = (color: string): string => colors[color] ?? color
  for (const [index, color] of Object.entries(value['loop-color'])) colors[`loop-color.${index}`] = resolve(color)
  for (const [index, highlight] of Object.entries(value.highlight.background)) {
    colors[`highlight.background.${index}`] = interactionTint(resolve(highlight.color), highlight.alpha)
  }
  return Object.freeze(colors)
}

export function useWorkbenchThemeColorTokens(): ComputedRef<Readonly<Record<string, string>> | undefined> {
  const source = inject(WorkbenchThemeKey, undefined)
  return computed(() => source?.value ? workbenchThemeColorTokens(source.value) : undefined)
}
