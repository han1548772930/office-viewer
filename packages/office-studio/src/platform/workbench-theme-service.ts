import type { Pinia } from 'pinia'
import { computed } from 'vue'
import { useWorkbenchThemeStore } from '../stores/workbench-theme-store'
import { normalizeWorkbenchTheme, workbenchThemeAccent, workbenchThemeForAccent, type WorkbenchTheme } from './workbench-theme-model'
import { workbenchAntTheme } from './workbench-theme'
import type { WorkbenchAccent } from './workbench-display'

export class WorkbenchThemeService {
  private disposed = false
  private readonly state: ReturnType<typeof useWorkbenchThemeStore>
  readonly currentTheme
  readonly darkMode
  readonly accent
  readonly config
  constructor(pinia: Pinia, initialTheme?: WorkbenchTheme, darkMode = false) {
    this.state = useWorkbenchThemeStore(pinia)
    if (initialTheme) this.state.setTheme(initialTheme)
    this.state.setDarkMode(darkMode)
    this.currentTheme = computed(() => this.state.currentTheme)
    this.darkMode = computed(() => this.state.darkMode)
    this.accent = computed(() => workbenchThemeAccent(this.state.currentTheme))
    this.config = computed(() => workbenchAntTheme(this.state.currentTheme, this.state.darkMode))
  }
  private assertLive(): void { if (this.disposed) throw new Error('工作台主题服务已释放。') }
  getCurrentTheme(): WorkbenchTheme { this.assertLive(); return normalizeWorkbenchTheme(this.state.currentTheme) }
  setTheme(value: WorkbenchTheme): void { this.assertLive(); this.state.setTheme(value) }
  isDarkMode(): boolean { this.assertLive(); return this.state.darkMode }
  toggleDarkMode(value: boolean): void { this.assertLive(); this.state.setDarkMode(value) }
  setAccent(value: WorkbenchAccent): void { this.setTheme(workbenchThemeForAccent(value, this.getCurrentTheme())) }
  dispose(): void { if (this.disposed) return; this.disposed = true; this.state.$dispose() }
}
