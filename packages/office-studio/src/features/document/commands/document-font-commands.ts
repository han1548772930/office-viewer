import type { DocumentModel } from '../../../domain/model'
import type { DocumentSelection } from '../model/document-model'
import { documentFontAssets, removeDocumentFontAsset, setDocumentFontAsset, type DocumentFontAsset } from '../fonts/document-font-assets'
import { assertDocumentPermission, type DocumentPermissionContext } from '../permissions/document-permissions'

export type DocumentFontCommand =
  | { id: 'doc.command.set-font-asset'; asset: DocumentFontAsset }
  | { id: 'doc.command.remove-font-asset'; fontId: string }
export function isDocumentFontCommand(command: { id: string }): command is DocumentFontCommand {
  return command.id === 'doc.command.set-font-asset' || command.id === 'doc.command.remove-font-asset'
}
export function executeDocumentFontCommand(model: DocumentModel, selection: DocumentSelection, command: DocumentFontCommand,
  permission: DocumentPermissionContext): DocumentSelection {
  assertDocumentPermission(model.permissionRules ?? [], permission, 'edit', [{ scope: 'document', id: permission.documentId }])
  if (command.id === 'doc.command.set-font-asset') setDocumentFontAsset(model, command.asset)
  else {
    if (typeof command.fontId !== 'string' || !command.fontId || command.fontId.length > 256) throw new TypeError('字体资源身份无效。')
    documentFontAssets(model); removeDocumentFontAsset(model, command.fontId)
  }
  return selection
}
