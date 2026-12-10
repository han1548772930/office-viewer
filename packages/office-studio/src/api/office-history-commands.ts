import type { OfficeStudio } from './office-studio.ts'
import { OFFICE_HISTORY_COMMANDS, openOfficeHistoryPanel } from '../features/history/office-history-ui.ts'

/** Stable product commands share the existing persistent history service and overlay owner. */
export function registerOfficeHistoryCommands(studio: OfficeStudio) {
  const registrations = Object.entries(OFFICE_HISTORY_COMMANDS).map(([kind, id]) => studio.registerCommand<{ unitId?: string } | undefined, boolean>(id, input => {
    const unitId = input?.unitId ?? (kind === 'docs' ? studio.activeDocumentId : studio.activeWorkbookId)
    if (typeof unitId !== 'string' || !unitId || (kind === 'docs' ? !studio.getDocumentModel(unitId) : !studio.getWorkbookModel(unitId))) return false
    return openOfficeHistoryPanel(studio, unitId)
  }))
  return { dispose: () => { for (const registration of registrations) registration.dispose() } }
}
