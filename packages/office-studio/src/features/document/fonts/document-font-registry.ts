import type { DocumentModel } from '../../../domain/model'
import { documentFontAssets, DocumentFontAssetError, normalizeDocumentFontAsset, type DocumentFontAsset } from './document-font-assets'
import { extractDocumentFontFace } from './document-font-face'

export interface DocumentLoadedFont { asset: DocumentFontAsset; bytes: Uint8Array; face: FontFace; cssFamily: string }
export interface DocumentLoadedFontSet { fonts: readonly DocumentLoadedFont[]; find(font: string): DocumentLoadedFont | undefined; resolveFont(font: string): string }
export interface DocumentFontPreparationOptions {
  signal?: AbortSignal
  isCurrent?(): boolean
  deadline?: number
  maximumBytes?: number
  onProgress?(completed: number, total: number): void
}
function assertCurrent(options: DocumentFontPreparationOptions): void {
  if (options.signal?.aborted) throw new DocumentFontAssetError('DOC_FONT_CANCELLED', '文档字体准备已取消。')
  if (options.isCurrent?.() === false) throw new DocumentFontAssetError('DOC_FONT_STALE', '文档字体准备结果已失效。')
  if (options.deadline !== undefined && performance.now() >= options.deadline) throw new DocumentFontAssetError('DOC_FONT_TIMEOUT', '文档字体准备超时。')
}
/** Browser font loading and hashing cannot be aborted, but their obsolete
 * awaiters can be released immediately without publishing a FontFace. */
function waitForFontPreparation<T>(promise: PromiseLike<T>, options: DocumentFontPreparationOptions): Promise<T> {
  assertCurrent(options)
  return new Promise<T>((resolve, reject) => {
    let settled = false, timer: ReturnType<typeof setTimeout> | undefined
    const finish = (error?: unknown, value?: T): void => {
      if (settled) return
      settled = true; if (timer !== undefined) clearTimeout(timer); options.signal?.removeEventListener('abort', cancel)
      if (error !== undefined) reject(error); else resolve(value!)
    }
    const cancel = (): void => finish(new DocumentFontAssetError('DOC_FONT_CANCELLED', '文档字体准备已取消。'))
    options.signal?.addEventListener('abort', cancel, { once: true })
    if (options.deadline !== undefined) timer = setTimeout(() => finish(new DocumentFontAssetError('DOC_FONT_TIMEOUT', '文档字体准备超时。')),
      Math.max(0, options.deadline - performance.now()))
    Promise.resolve(promise).then(value => { try { assertCurrent(options); finish(undefined, value) } catch (error) { finish(error) } }, error => finish(error))
  })
}
function decode(value: string): Uint8Array<ArrayBuffer> {
  const binary = atob(value.slice(value.indexOf(',') + 1)), bytes = new Uint8Array(binary.length)
  for (let index = 0; index < binary.length; index++) bytes[index] = binary.charCodeAt(index)
  return bytes
}
async function digest(bytes: Uint8Array<ArrayBuffer>): Promise<string> {
  if (!globalThis.crypto?.subtle) throw new DocumentFontAssetError('DOC_FONT_PLATFORM', '字体资源需要浏览器 SHA-256 支持。')
  const value = await crypto.subtle.digest('SHA-256', bytes)
  return Array.from(new Uint8Array(value), byte => byte.toString(16).padStart(2, '0')).join('')
}
export async function createDocumentFontAsset(bytes: Uint8Array, family: string, options: Partial<Pick<DocumentFontAsset, 'weight' | 'style' | 'faceIndex' | 'features' | 'variations' | 'language'>> = {}): Promise<DocumentFontAsset> {
  const faceIndex = options.faceIndex ?? 0
  extractDocumentFontFace(bytes, faceIndex)
  // Public callers still own their view. Hash and serialize a single snapshot
  // so a mutation while Web Crypto is pending cannot change the saved bytes.
  const captured = new Uint8Array(bytes)
  const sha256 = await digest(captured), chunks: string[] = []
  for (let index = 0; index < captured.length; index += 8192) chunks.push(String.fromCharCode(...captured.subarray(index, index + 8192)))
  const collection = captured[0] === 0x74 && captured[1] === 0x74 && captured[2] === 0x63 && captured[3] === 0x66
  const type = collection ? 'collection' : captured[0] === 0x4f && captured[1] === 0x54 ? 'otf' : 'ttf'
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
  private familyId = 0
  private generation = 0
  private active?: AbortController
  private disposed = false
  private readonly host: Document;
  constructor(host: Document) {
    this.host = host;
    }
  async prepare(model: DocumentModel, options: DocumentFontPreparationOptions = {}): Promise<DocumentLoadedFontSet> {
    assertCurrent(options)
    if (this.disposed || !this.host.fonts) throw new DocumentFontAssetError('DOC_FONT_PLATFORM', '文档字体宿主不可用或已释放。')
    const assets = documentFontAssets(model), controller = new AbortController(), generation = ++this.generation
    this.active?.abort(); this.active = controller
    const cancel = () => controller.abort()
    options.signal?.addEventListener('abort', cancel, { once: true })
    const current = { ...options, deadline: options.deadline ?? performance.now() + 30_000,
      signal: controller.signal, isCurrent: () => !this.disposed && generation === this.generation && options.isCurrent?.() !== false }
    try { return await this.prepareCandidate(assets, current) }
    finally { options.signal?.removeEventListener('abort', cancel); if (this.active === controller) this.active = undefined }
  }
  private async prepareCandidate(assets: DocumentFontAsset[], options: DocumentFontPreparationOptions): Promise<DocumentLoadedFontSet> {
    const fonts: DocumentLoadedFont[] = [], families = new Map(this.families), used = new Set<string>(), maximum = options.maximumBytes ?? 128 * 1024 * 1024
    if (!Number.isSafeInteger(maximum) || maximum < 0) throw new DocumentFontAssetError('DOC_FONT_MEMORY_LIMIT', '文档字体内存预算无效。')
    const resident = [...this.loaded.values()].reduce((bytes, value) => bytes + value.bytes.byteLength, 0)
    let bytes = 0, stagedBytes = 0
    if (assets.length) options.onProgress?.(0, assets.length)
    for (const asset of assets) {
      assertCurrent(options); used.add(asset.id)
      let loaded = this.loaded.get(asset.id)
      if (!loaded || JSON.stringify(loaded.asset) !== JSON.stringify(asset)) {
        const estimatedInput = Math.ceil((asset.source.length - asset.source.indexOf(',') - 1) / 4) * 3
        if (resident + stagedBytes + estimatedInput * 3 > maximum) throw new DocumentFontAssetError('DOC_FONT_MEMORY_LIMIT', '文档字体准备超过内存预算。')
        const input = decode(asset.source)
        if (await waitForFontPreparation(digest(input), options) !== asset.sha256) throw new DocumentFontAssetError('DOC_FONT_HASH', '文档字体内容与 SHA-256 不一致。')
        assertCurrent(options)
        const familyKey = asset.family.toLocaleLowerCase('en-US'), cssFamily = families.get(familyKey) ?? `${this.prefix}_${this.familyId++}`
        families.set(familyKey, cssFamily)
        const faceBytes = extractDocumentFontFace(input, asset.faceIndex), Font = this.host.defaultView?.FontFace ?? globalThis.FontFace
        if (!Font) throw new DocumentFontAssetError('DOC_FONT_PLATFORM', '浏览器不支持文档字体加载。')
        const face = new Font(cssFamily, faceBytes.buffer,
          { style: asset.style, weight: String(asset.weight), ...(asset.variations?.length ? { variationSettings: asset.variations.map(value => `"${value.tag}" ${value.value}`).join(', ') } : {}) })
        await waitForFontPreparation(face.load(), options); assertCurrent(options)
        loaded = { asset, bytes: faceBytes, face, cssFamily }; stagedBytes += faceBytes.byteLength
      }
      bytes += loaded.bytes.byteLength
      if (bytes > maximum) throw new DocumentFontAssetError('DOC_FONT_MEMORY_LIMIT', '文档已加载字体超过内存预算。')
      fonts.push(loaded)
      options.onProgress?.(fonts.length, assets.length)
      await waitForFontPreparation(new Promise<void>(resolve => setTimeout(resolve, 0)), options)
    }
    assertCurrent(options)
    const added: FontFace[] = []
    try {
      for (const loaded of fonts) if (this.loaded.get(loaded.asset.id) !== loaded) { this.host.fonts.add(loaded.face); added.push(loaded.face) }
      assertCurrent(options)
    } catch (error) { for (const face of added) this.host.fonts.delete(face); throw error }
    for (const [id, loaded] of this.loaded) if (!used.has(id) || fonts.find(value => value.asset.id === id) !== loaded) this.host.fonts.delete(loaded.face)
    this.loaded.clear(); for (const loaded of fonts) this.loaded.set(loaded.asset.id, loaded)
    this.families.clear(); for (const [family, css] of families) if (fonts.some(loaded => loaded.cssFamily === css)) this.families.set(family, css)
    return { fonts, find: font => find(fonts, font), resolveFont(font) {
      const loaded = fonts.find(value => matchesFamily(value, fontFamily(font)))
      return loaded ? font.replace(/(px\s+)(?:"[^"]+"|'[^']+'|[^,]+)/u, (_all, prefix: string) => `${prefix}"${loaded.cssFamily}"`) : font
    } }
  }
  get estimatedBytes(): number { return [...this.loaded.values()].reduce((bytes, value) => bytes + value.bytes.byteLength, 0) }
  dispose(): void { if (this.disposed) return; this.disposed = true; this.generation++; this.active?.abort(); this.active = undefined; for (const loaded of this.loaded.values()) this.host.fonts.delete(loaded.face); this.loaded.clear(); this.families.clear() }
}
