import { computed, ref, watch } from 'vue'
import { defaultWorkbenchTheme, isRibbonVariant, supportedOfficeLocales, WORKBENCH_ACCENTS, WORKBENCH_CHROME, WORKBENCH_ZOOMS, type WorkbenchAccent, type WorkbenchThemeService } from '@office-studio/office-studio'

const prefix = 'office-studio.'
export function readDisplayPreferences(storage: Pick<Storage, 'getItem'>) {
  const get = (key: string) => storage.getItem(prefix + key)
  const variant = get('ribbon-variant'), theme = get('theme'), storedDirection = get('direction')
  const direction: 'rtl' | 'ltr' | undefined = storedDirection === 'rtl' || storedDirection === 'ltr' ? storedDirection : undefined
  return {
    ribbon: isRibbonVariant(variant) ? variant : 'grid' as const,
    direction,
    dark: get('appearance') === 'dark',
    accent: theme && Object.hasOwn(WORKBENCH_ACCENTS, theme) ? theme as WorkbenchAccent : 'blue' as const,
    region: supportedOfficeLocales.find(value => value === get('region')) ?? 'auto' as const,
    chrome: WORKBENCH_CHROME.find(value => value === get('chrome')) ?? 'full',
    zoom: WORKBENCH_ZOOMS.find(value => value === Number(get('zoom'))) ?? 100,
  }
}

export function useDisplayPreferences(storage: Storage, themeService?: WorkbenchThemeService) {
  const p = ref(readDisplayPreferences(storage))
  if (themeService) {
    themeService.setAccent(p.value.accent)
    const customTheme = storage.getItem(prefix + 'custom-theme')
    if (customTheme) {
      try { themeService.setTheme(JSON.parse(customTheme)) }
      catch { storage.removeItem(prefix + 'custom-theme') }
    }
    themeService.toggleDarkMode(p.value.dark)
    watch(themeService.currentTheme, value => {
      const accent = themeService.accent.value
      if (accent) p.value.accent = accent
      storage.setItem(prefix + 'custom-theme', JSON.stringify(value))
    }, { flush: 'sync' })
    watch(themeService.darkMode, value => { p.value.dark = value }, { flush: 'sync' })
  }
  watch(p, value => {
    for (const [key, setting] of Object.entries({ 'ribbon-variant': value.ribbon, appearance: value.dark ? 'dark' : 'light', theme: value.accent, region: value.region, chrome: value.chrome, zoom: value.zoom })) storage.setItem(prefix + key, String(setting))
    if (value.direction) { storage.setItem(prefix + 'direction', value.direction); return }
    storage.removeItem(prefix + 'direction')
  }, { deep: true, flush: 'sync' })
  function reset() {
    themeService?.setTheme(defaultWorkbenchTheme())
    themeService?.toggleDarkMode(false)
    p.value = { ribbon: 'grid', direction: undefined, dark: false, accent: 'blue', region: 'auto', chrome: 'full', zoom: 100 }
    for (const key of ['ribbon-variant', 'direction', 'appearance', 'theme', 'custom-theme', 'region', 'chrome', 'zoom', 'locale']) storage.removeItem(prefix + key)
  }
  function setAccent(value: WorkbenchAccent) { if (themeService) themeService.setAccent(value); else p.value.accent = value }
  function setDarkMode(value: boolean) { if (themeService) themeService.toggleDarkMode(value); else p.value.dark = value }
  return { p, reset, setAccent, setDarkMode, display: computed(() => ({ chrome: p.value.chrome, zoom: p.value.zoom })) }
}
