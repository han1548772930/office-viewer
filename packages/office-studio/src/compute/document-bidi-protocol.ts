export const DOCUMENT_BIDI_UNICODE_VERSION = '17.0.0' as const
export interface DocumentBidiParams {
  unicodeVersion: typeof DOCUMENT_BIDI_UNICODE_VERSION
  textUnits: number
  paragraphCount: number
}
export interface DocumentBidiTask {
  kind: 'documentBidi'
  text: Uint16Array
  /** Source-order [startUTF16, lengthUTF16] pairs covering the text once. */
  paragraphs: Uint32Array
  /** 0=auto, 1=ltr, 2=rtl. */
  directions: Uint8Array
  params: DocumentBidiParams
}
export interface DocumentBidiOutput {
  kind: 'documentBidi'
  unicodeVersion: typeof DOCUMENT_BIDI_UNICODE_VERSION
  levels: Uint8Array
  /** Real UAX9 paragraphs can occur inside one editor paragraph. */
  baseLevels: Uint8Array
  paragraphLevels: Uint8Array
}

