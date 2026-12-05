import type { DocumentContentControl } from '../../../domain/model'

/** The native picture marker identifies the field. Imported artwork and an
 * ordinary picture replacement never establish signer identity or a signature. */
export function isDocumentNativeSignatureField(control: Pick<DocumentContentControl, 'type' | 'metadata'>): boolean {
  return control.type === 'picture' && control.metadata?.nativeSignatureForm === true
}
