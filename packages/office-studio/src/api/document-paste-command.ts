import type { DocumentCommand } from '../features/document/commands/document-commands'

export const CHANGE_DOCUMENT_PASTE_MODE = 'doc.command.change-paste-mode'

export type DocumentClipboardCommand = DocumentCommand & {
  id: 'doc.command.insert-text' | 'doc.command.paste-blocks' | 'doc.command.table-set-range-text'
}

export interface DocumentPasteModeCommandRequest {
  unitId: string
  receipt: string
  command: DocumentClipboardCommand
}

export function isDocumentClipboardCommand(command: DocumentCommand | undefined): command is DocumentClipboardCommand {
  return command?.id === 'doc.command.insert-text' || command?.id === 'doc.command.paste-blocks' || command?.id === 'doc.command.table-set-range-text'
}
