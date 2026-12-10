import { defineAsyncComponent } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { officeServerPluginForUnit } from '../collaboration/office-server-plugin.ts'
import { useOfficeServerStore } from '../collaboration/office-server-store.ts'
import { workbenchMenuRegistryFor } from '../../platform/ribbon/workbench-menu-registry.ts'

export const OFFICE_HISTORY_COMMANDS = Object.freeze({ docs: 'docs-history-ui.operation.open', sheets: 'sheets-history-ui.operation.open' })
const OfficeHistoryPanel = defineAsyncComponent(() => import('./views/OfficeHistoryPanel.vue'))

/** Persistent history belongs to the live service session, including read-only users. */
export function canOpenOfficeHistory(studio: OfficeStudio, unitId: string): boolean {
  if (studio.isDisposed || !unitId || !studio.getDocumentModel(unitId) && !studio.getWorkbookModel(unitId)) return false
  const store = useOfficeServerStore(studio.pinia)
  const state = store.connections[unitId], policy = store.policies[unitId]
  return !!state && state.status !== 'closed' && policy?.capabilities.view === true
    && !!officeServerPluginForUnit(studio, unitId)?.session(unitId)
}

export function openOfficeHistoryPanel(studio: OfficeStudio, unitId: string): boolean {
  if (!canOpenOfficeHistory(studio, unitId)) return false
  const plugin = officeServerPluginForUnit(studio, unitId)!, session = plugin.session(unitId)!
  workbenchMenuRegistryFor(studio).ui.open('sidebar', { id: 'office-edit-history', unitId, title: '编辑历史', width: 320,
    component: OfficeHistoryPanel, props: { studio, unitId, plugin, session } })
  return true
}
