import type { NativePdfTaskOptions } from './pdf-native-client.ts'

export const PdfImageSourceTypes = Object.freeze({ URL: 'URL', UUID: 'UUID', BASE64: 'BASE64' } as const)
export type PdfImageSourceType = typeof PdfImageSourceTypes[keyof typeof PdfImageSourceTypes]
export interface PdfImageSourceOptions extends NativePdfTaskOptions {
  /** Explicitly disambiguate opaque IDs whose spelling also looks like base64. */
  imageSourceType?: PdfImageSourceType
}

export interface PdfImageResolveRequest {
  readonly unitId: string
  readonly pageId: string
  readonly source: string
  readonly maxBytes: number
  readonly signal: AbortSignal
}
/** Resolve a host UUID to immutable image bytes. The editor never persists the lookup key. */
export type PdfImageResolver = (request: PdfImageResolveRequest) => Promise<Blob>

export function isPdfImageSourceType(value: unknown): value is PdfImageSourceType {
  return value === 'URL' || value === 'UUID' || value === 'BASE64'
}

export function pdfImageSourceType(source: Blob | string, hint?: PdfImageSourceType): PdfImageSourceType | undefined {
  if (hint !== undefined && !isPdfImageSourceType(hint)) throw new TypeError('Invalid PDF image source type.')
  if (typeof source !== 'string') return hint
  if (!source.trim()) throw new TypeError('Invalid PDF image source.')
  if (hint) return hint
  if (/^https?:\/\//i.test(source)) return 'URL'
  if (/^data:/i.test(source) || /^[a-z\d+/]+={0,2}$/i.test(source.replace(/\s/g, ''))) return 'BASE64'
  return 'UUID'
}

/** Bound the encoded input as well as the decoded Blob. MIME and suffix do not bypass native signature checks. */
export async function readPdfBase64Image(source: string, limit: number, signal: AbortSignal): Promise<Blob> {
  const maxEncoded = Math.ceil(limit / 3) * 4
  if (source.length > maxEncoded + 64) throw new RangeError('Oversized PDF image data URL.')
  const prefix = /^data:image\/(?:avif|bmp|gif|jpeg|png|webp);base64,/i.exec(source)?.[0]
  const payload = source.slice(prefix?.length ?? 0).replace(/\s/g, '')
  if (payload.length > maxEncoded || !/^[a-z\d+/]+={0,2}$/i.test(payload)) throw new TypeError('Invalid PDF image data URL.')
  const response = await fetch(`${prefix ?? 'data:application/octet-stream;base64,'}${payload}`, { signal })
  return response.blob()
}

/** Release the caller even when an unloading provider ignores its signal. */
export async function resolvePdfImage(resolver: PdfImageResolver, request: PdfImageResolveRequest): Promise<Blob> {
  const { signal } = request
  signal.throwIfAborted()
  let cancel!: () => void
  const aborted = new Promise<never>((_, reject) => { cancel = () => reject(signal.reason) })
  signal.addEventListener('abort', cancel, { once: true })
  try {
    const pending = Promise.resolve().then(() => {
      signal.throwIfAborted()
      return resolver(Object.freeze(request))
    })
    return await Promise.race([pending, aborted])
  } finally { signal.removeEventListener('abort', cancel) }
}
