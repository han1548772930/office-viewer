import type { DocumentImage } from '../model/document-model'
import { normalizeDocumentImage } from '../images/document-image-model'
import { sheetImageResourceFromDataUrl } from '../../sheet-images/sheet-image-source'

export const DOCUMENT_SIGNATURE_LIBRARY_LIMIT = 3
export const DOCUMENT_SIGNATURE_LIBRARY_STORAGE_UNITS = 2 * 1024 * 1024
export interface DocumentSignatureLibrarySnapshot { version: 1; images: DocumentImage[] }

/** ONLYOFFICE web-apps PdfSavedSignatureMenu.js: get/add/removeSavedSignature,
 * f79972a400c3a696490094961772d1f86fac1b82. Keep three most recent unique images.
 * This independent adapter retains only portable artwork, never a document's
 * resource IDs, anchor, author geometry or certificate assertions. */
export function documentSignatureLibraryImage(value: unknown): DocumentImage {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new TypeError('保存的签名图片无效。')
  const image = value as DocumentImage
  if (typeof image.src !== 'string' || image.src.length > DOCUMENT_SIGNATURE_LIBRARY_STORAGE_UNITS
    || !/^data:image\/(?:png|jpeg|gif|webp|bmp);base64,[\da-z+/]+={0,2}$/i.test(image.src)) throw new RangeError('保存签名需要预算内的完整图片。')
  const normalized = normalizeDocumentImage(image)
  const resource = sheetImageResourceFromDataUrl(normalized.src, 'saved-signature', 'saved-signature')
  return { src: normalized.src, width: normalized.width, height: normalized.height, mimeType: resource.mimeType,
    alt: normalized.alt?.slice(0, 256) ?? '保存的签名', keepAspectRatio: true, wrappingStyle: 'inline',
    intrinsicWidth: resource.width, intrinsicHeight: resource.height }
}

export function readDocumentSignatureLibrary(value: string | null): DocumentSignatureLibrarySnapshot {
  if (!value) return { version: 1, images: [] }
  if (value.length > DOCUMENT_SIGNATURE_LIBRARY_STORAGE_UNITS) throw new RangeError('保存的签名图库超过存储预算。')
  const parsed: unknown = JSON.parse(value)
  if (!parsed || typeof parsed !== 'object' || !('version' in parsed) || parsed.version !== 1
    || !('images' in parsed) || !Array.isArray(parsed.images) || parsed.images.length > DOCUMENT_SIGNATURE_LIBRARY_LIMIT) throw new TypeError('保存的签名图库版本或条目无效。')
  const seen = new Set<string>(), images: DocumentImage[] = []
  for (const value of parsed.images) {
    const image = documentSignatureLibraryImage(value)
    if (!seen.has(image.src)) { seen.add(image.src); images.push(image) }
  }
  return { version: 1, images }
}

export function addDocumentSignatureLibraryImage(current: DocumentSignatureLibrarySnapshot, value: DocumentImage): DocumentSignatureLibrarySnapshot {
  const image = documentSignatureLibraryImage(value)
  const next: DocumentSignatureLibrarySnapshot = { version: 1,
    images: [image, ...current.images.filter(entry => entry.src !== image.src)].slice(0, DOCUMENT_SIGNATURE_LIBRARY_LIMIT) }
  if (JSON.stringify(next).length > DOCUMENT_SIGNATURE_LIBRARY_STORAGE_UNITS) throw new RangeError('签名图库存储空间不足，请先删除较大的图片。')
  return next
}
