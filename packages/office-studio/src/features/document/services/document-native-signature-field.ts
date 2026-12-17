import { DocControlType } from '../../../domain/document-kinds'
import type { DocumentContentControl } from '../../../domain/model'

/** ONLYOFFICE web-apps DocumentHolderExt.js:1749-1804 (f79972a4) fills this
 * electronic form signature with typed/drawn/uploaded artwork via
 * asc_SetSignatureProps. Certificate/OPC signatures use a separate workflow;
 * this marker identifies the form type and makes no cryptographic claim. */
export function isDocumentNativeSignatureField(control: Pick<DocumentContentControl, 'type' | 'metadata'>): boolean {
  return control.type === DocControlType.Picture && control.metadata?.nativeSignatureForm === true
}
