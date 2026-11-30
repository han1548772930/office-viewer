import type { DocumentModel } from '../../../domain/model'
import { documentFontAssets, DocumentFontAssetError, normalizeDocumentFontAsset, type DocumentFontAsset } from './document-font-assets'
import { extractDocumentFontFace } from './document-font-face'

export interface DocumentLoadedFont { asset: DocumentFontAsset; bytes: Uint8Array; face: FontFace; cssFamily: string }
export interface DocumentLoadedFontSet { fonts: readonly DocumentLoadedFont[]; find(font: string): DocumentLoadedFont | undefined; resolveFont(font: string): string }
export interface DocumentFontPreparationOptions { signal?: AbortSignal; isCurrent?(): boolean; deadline?: number; maximumBytes?: number }
function assertCurrent(options: DocumentFontPreparationOptions): void {
  if (options.signal?.aborted) throw new DocumentFontAssetError('DOC_FONT_CANCELLED', '文档字体准备已取消。')
  if (options.isCurrent?.() === false) throw new DocumentFontAssetError('DOC_FONT_STALE', '文档字体准备结果已失效。')
  if (options.deadline !== undefined && performance.now() >= options.deadline) throw new DocumentFontAssetError('DOC_FONT_TIMEOUT', '文档字体准备超时。')
}
function decode(value: string): Uint8Array {
  const binary = atob(value.slice(value.indexOf(',') + 1)), bytes = new Uint8Array(binary.length)
  for (let index = 0; index < binary.length; index++) bytes[index] = binary.charCodeAt(index)
  return bytes
}
async function digest(bytes: Uint8Array): Promise<string> {
  if (!globalThis.crypto?.subtle) throw new DocumentFontAssetError('DOC_FONT_PLATFORM', '字体资源需要浏览器 SHA-256 支持。')
  const value = await crypto.subtle.digest('SHA-256', bytes)
  return Array.from(new Uint8Array(value), byte => byte.toString(16).padStart(2, '0')).join('')
}
export async function createDocumentFontAsset(bytes: Uint8Array, family: string, options: Partial<Pick<DocumentFontAsset, 'weight' | 'style' | 'faceIndex' | 'features' | 'variations' | 'language'>> = {}): Promise<DocumentFontAsset> {
  const faceIndex = options.faceIndex ?? 0
  extractDocumentFontFace(bytes, faceIndex)
  const sha256 = await digest(bytes), chunks: string[] = []
  for (let index = 0; index < bytes.length; index += 8192) chunks.push(String.fromCharCode(...bytes.subarray(index, index + 8192)))
  const collection = bytes[0] === 0x74 && bytes[1] === 0x74 && bytes[2] === 0x63 && bytes[3] === 0x66
  const type = collection ? 'collection' : bytes[0] === 0x4f && bytes[1] === 0x54 ? 'otf' : 'ttf'
  return normalizeDocumentFontAsset({ id: `font:${sha256}:${faceIndex}`, family, weight: 400, style: 'normal', ...options, faceIndex,
    sha256, source: `data:font/${type};base64,${btoa(chunks.join(''))}` })
}
function fontFamily(font: string): string {
  const family = /px\s+(?:"([^"]+)"|'([^']+)'|([^,]+))/u.exec(font)
  return (family?.[1] ?? family?.[2] ?? family?.[3] ?? '').trim().toLocaleLowerCase('en-US')
}
function matchesFamily(value: DocumentLoadedFont, name: string): boolean {
  return value.asset.family.toLocaleLowerCase('en-US') === name || value.cssFamily.toLocaleLowerCase('en-US') === name
}
function find(fonts: readonly DocumentLoadedFont[], font: string): DocumentLoadedFont | undefined {
  const name = fontFamily(font)
  const weight = /(?:^|\s)bold(?:\s|$)/u.test(font) ? 700 : 400, style = /(?:^|\s)italic(?:\s|$)/u.test(font) ? 'italic' : 'normal'
  return fonts.find(value => matchesFamily(value, name) && value.asset.style === style && value.asset.weight === weight)
}
let registryId = 0
/** Every owner removes only the FontFace objects it added. Font bytes and
 * browser faces have the same selected TTC face and declared style. */
export class DocumentFontRegistry {
  private readonly loaded = new Map<string, DocumentLoadedFont>()
  private readonly families = new Map<string, string>()
  private readonly prefix = `OfficeDocumentFont_${++registryId}`
  private disposed = false
  constructor(private readonly host: Document) {}
  async prepare(model: DocumentModel, options: DocumentFontPreparationOptions = {}): Promise<DocumentLoadedFontSet> {
    assertCurrent(options)
    if (this.disposed || !this.host.fonts) throw new DocumentFontAssetError('DOC_FONT_PLATFORM', '文档字体宿主不可用或已释放。')
    const assets = documentFontAssets(model), fonts: DocumentLoadedFont[] = [], used = new Set<string>(), maximum = options.maximumBytes ?? 128 * 1024 * 1024
    let bytes = 0
    for (const asset of assets) {
      assertCurrent(options); used.add(asset.id)
      let loaded = this.loaded.get(asset.id)
      if (!loaded || JSON.stringify(loaded.asset) !== JSON.stringify(asset)) {
        const input = decode(asset.source)
        if (bytes + input.byteLength * 3 > maximum) throw new DocumentFontAssetError('DOC_FONT_MEMORY_LIMIT', '文档字体准备超过内存预算。')
        if (await digest(input) !== asset.sha256) throw new DocumentFontAssetError('DOC_FONT_HASH', '文档字体内容与 SHA-256 不一致。')
        assertCurrent(options)
        const familyKey = asset.family.toLocaleLowerCase('en-US'), cssFamily = this.families.get(familyKey) ?? `${this.prefix}_${this.families.size}`
        this.families.set(familyKey, cssFamily)
        const faceBytes = extractDocumentFontFace(input, asset.faceIndex), face = new FontFace(cssFamily, faceBytes,
          { style: asset.style, weight: String(asset.weight), ...(asset.variations?.length ? { variationSettings: asset.variations.map(value => `"${value.tag}" ${value.value}`).join(', ') } : {}) })
        await face.load(); assertCurrent(options)
        if (this.disposed) throw new DocumentFontAssetError('DOC_FONT_CANCELLED', '文档字体宿主已释放。')
        if (loaded) this.host.fonts.delete(loaded.face)
        loaded = { asset, bytes: faceBytes, face, cssFamily }; this.host.fonts.add(face); this.loaded.set(asset.id, loaded)
      }
      bytes += loaded.bytes.byteLength
      if (bytes > maximum) throw new DocumentFontAssetError('DOC_FONT_MEMORY_LIMIT', '文档已加载字体超过内存预算。')
      fonts.push(loaded)
      await new Promise<void>(resolve => setTimeout(resolve, 0)); assertCurrent(options)
    }
    for (const [id, loaded] of this.loaded) if (!used.has(id)) { this.host.fonts.delete(loaded.face); this.loaded.delete(id) }
    return { fonts, find: font => find(fonts, font), resolveFont(font) {
      const loaded = fonts.find(value => matchesFamily(value, fontFamily(font)))
      return loaded ? font.replace(/(px\s+)(?:"[^"]+"|'[^']+'|[^,]+)/u, (_all, prefix: string) => `${prefix}"${loaded.cssFamily}"`) : font
    } }
  }
  dispose(): void { if (this.disposed) return; this.disposed = true; for (const loaded of this.loaded.values()) this.host.fonts.delete(loaded.face); this.loaded.clear(); this.families.clear() }
}
