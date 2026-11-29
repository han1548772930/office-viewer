import type { DocumentHyperlink } from '../services/document-hyperlinks'
import type { DocumentAuxiliaryBlockHost } from '../model/document-block-host'

export type DocumentHyperlinkPopupAction = 'open' | 'copy' | 'edit' | 'remove' | 'close'
export interface DocumentCanvasHyperlinkInfo {
  link: DocumentHyperlink; host?: DocumentAuxiliaryBlockHost; disabled: boolean; editable: boolean
  reason?: string; error?: string; copying?: boolean
}
