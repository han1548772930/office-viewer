import type { OfficeStudio } from './office-studio.ts'
import { OFFICE_HISTORY_COMMANDS, openOfficeHistoryPanel } from '../features/history/office-history-ui.ts'
import { officeServerPluginForUnit } from '../features/collaboration/office-server-plugin.ts'

export interface OfficeHistoryCommandInput { unitId?: string }

function historyUnitId(studio: OfficeStudio, kind: 'docs' | 'sheets', input: unknown): string | undefined {
  if (input !== undefined && (!input || typeof input !== 'object' || Array.isArray(input))) return
  const descriptor = input === undefined ? undefined : Object.getOwnPropertyDescriptor(input, 'unitId')
  if (descriptor && (!('value' in descriptor) || descriptor.value !== undefined && (typeof descriptor.value !== 'string' || !descriptor.value))) return
  return descriptor?.value ?? (kind === 'docs' ? studio.activeDocumentId : studio.activeWorkbookId)
}

/** Capture before command callbacks so an old history request cannot open a
 * panel for a replacement model, service session, user or implicit target. */
export function captureOfficeHistoryCommandTarget(studio: OfficeStudio, commandId: string, input: unknown) {
  const kind = commandId === OFFICE_HISTORY_COMMANDS.docs ? 'docs' : commandId === OFFICE_HISTORY_COMMANDS.sheets ? 'sheets' : undefined
  if (!kind) return
  const unitId = historyUnitId(studio, kind, input), userId = studio.currentUserId
  const model = unitId ? kind === 'docs' ? studio.getDocumentModel(unitId) : studio.getWorkbookModel(unitId) : undefined
  const session = unitId ? officeServerPluginForUnit(studio, unitId)?.session(unitId) : undefined
  return { unitId, assertCurrent: () => {
    const nextId = historyUnitId(studio, kind, input)
    const nextModel = unitId ? kind === 'docs' ? studio.getDocumentModel(unitId) : studio.getWorkbookModel(unitId) : undefined
    const nextSession = unitId ? officeServerPluginForUnit(studio, unitId)?.session(unitId) : undefined
    if (studio.isDisposed || nextId !== unitId || studio.currentUserId !== userId || nextModel !== model || nextSession !== session) {
      throw new DOMException('Office edit-history context changed.', 'AbortError')
    }
  } }
}

/** Stable product commands share the existing persistent history service and overlay owner. */
export function registerOfficeHistoryCommands(studio: OfficeStudio) {
  const registrations = Object.entries(OFFICE_HISTORY_COMMANDS).map(([kind, id]) => studio.registerCommand<OfficeHistoryCommandInput | undefined, boolean>(id, input => {
    const unitId = historyUnitId(studio, kind as 'docs' | 'sheets', input)
    if (typeof unitId !== 'string' || !unitId || (kind === 'docs' ? !studio.getDocumentModel(unitId) : !studio.getWorkbookModel(unitId))) return false
    return openOfficeHistoryPanel(studio, unitId)
  }))
  return { dispose: () => { for (const registration of registrations) registration.dispose() } }
}
