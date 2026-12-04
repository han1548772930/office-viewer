import type { OfficeStudio } from './office-studio'
import { documentAutoCorrectSettings, setDocumentAutoCorrectSettings, type DocumentAutoCorrectSettings } from '../features/document/model/document-auto-correct'
import { assertDocumentPermission } from '../features/document/permissions/document-permissions'

export const DOCUMENT_AUTO_CORRECT_COMMANDS = {
  get: 'doc.operation.get-auto-correct-settings', set: 'doc.command.set-auto-correct-settings',
} as const
interface Target { unitId: string; expectedRevision?: number }
const registered = new WeakSet<OfficeStudio>()

export function registerDocumentAutoCorrectCommands(api: OfficeStudio): void {
  if (registered.has(api)) return
  const fresh = (input: Target) => {
    const model = api.getDocumentModel(input.unitId)
    if (!model || api.isDisposed || input.expectedRevision !== undefined && api.getDocumentRevision(input.unitId) !== input.expectedRevision) {
      throw new Error('文档已改变，请重新打开自动更正设置。')
    }
    api.assertContentReadAllowed(input.unitId)
    return model
  }
  api.registerCommand<Target, DocumentAutoCorrectSettings>(DOCUMENT_AUTO_CORRECT_COMMANDS.get, input => {
    const model = fresh(input)
    assertDocumentPermission(model.permissionRules ?? [], { documentId: input.unitId, userId: api.currentUserId }, 'view')
    return documentAutoCorrectSettings(model)
  })
  api.registerCommand<Target & { settings: unknown }, boolean>(DOCUMENT_AUTO_CORRECT_COMMANDS.set, input => {
    fresh(input)
    return api.commitDocument(input.unitId, 'AutoCorrect settings', draft => {
      assertDocumentPermission(draft.permissionRules ?? [], { documentId: input.unitId, userId: api.currentUserId }, 'edit')
      setDocumentAutoCorrectSettings(draft, input.settings)
    })
  })
  registered.add(api)
}
