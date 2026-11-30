import type { OfficeStudio } from '../../api/office-studio.ts'
import type { ApiEventMap } from '../../api/events.ts'

/** UI drafts distinguish a successful no-op from a canceled public command. */
export function executeSheetWorkbenchCommand<P, R>(studio: OfficeStudio, id: string, params: P): R {
  const state: { before?: ApiEventMap['BeforeCommandExecute'] } = {}
  const listener = studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === id && event.params === params) state.before = event
  })
  try {
    const result = studio.executeCommandSync<P, R>(id, params)
    if (state.before?.cancel) throw new Error(`Command was canceled: ${id}`)
    return result
  } finally { listener.dispose() }
}

export async function executeSheetWorkbenchCommandAsync<P, R>(studio: OfficeStudio, id: string, params: P): Promise<R> {
  const state: { before?: ApiEventMap['BeforeCommandExecute'] } = {}
  const listener = studio.events.addEvent('BeforeCommandExecute', event => {
    if (event.id === id && event.params === params) state.before = event
  })
  try {
    const result = await studio.executeCommand<P, R>(id, params)
    if (state.before?.cancel) throw new Error(`Command was canceled: ${id}`)
    return result
  } finally { listener.dispose() }
}
