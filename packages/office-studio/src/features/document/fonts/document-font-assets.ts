import type { DocumentModel } from '../../../domain/model'

export const DOCUMENT_FONT_ASSETS_KEY = 'documentFontAssets'
export interface DocumentFontAsset {
  id: string
  family: string
  weight: number
  style: 'normal' | 'italic'
  faceIndex: number
  source: string
  sha256: string
  language?: string
  features?: string[]
  variations?: Array<{ tag: string; value: number }>
}
export interface DocumentFontAssets { version: 1; assets: DocumentFontAsset[] }
export class DocumentFontAssetError extends Error {
  readonly code: string;
  constructor(code: string, message: string) { super(message);
    this.code = code;
     this.name = 'DocumentFontAssetError' }
}
const record = (value: unknown): value is Record<string, unknown> => value !== null && typeof value === 'object' && !Array.isArray(value)
const integer = (value: unknown, minimum: number, maximum: number): value is number => typeof value === 'number' && Number.isSafeInteger(value) && value >= minimum && value <= maximum
export function normalizeDocumentFontAsset(value: unknown): DocumentFontAsset {
  if (!record(value) || typeof value.id !== 'string' || !value.id.trim() || value.id.length > 256 || typeof value.family !== 'string'
    || !value.family.trim() || value.family.length > 256 || /[\u0000-\u001f"'\\]/u.test(value.family)
    || !integer(value.weight, 1, 1000) || value.style !== 'normal' && value.style !== 'italic' || !integer(value.faceIndex, 0, 65_535)
    || typeof value.sha256 !== 'string' || !/^[a-f0-9]{64}$/.test(value.sha256) || typeof value.source !== 'string'
    || !/^data:font\/(?:ttf|otf|collection);base64,[A-Za-z0-9+/]*={0,2}$/.test(value.source) || value.source.length > 90_000_000
    || value.language !== undefined && (typeof value.language !== 'string' || value.language.length > 128)
    || value.features !== undefined && (!Array.isArray(value.features) || value.features.length > 256 || value.features.some(item => typeof item !== 'string' || item.length > 128))
    || value.variations !== undefined && (!Array.isArray(value.variations) || value.variations.length > 256 || value.variations.some(item => !record(item)
      || typeof item.tag !== 'string' || !/^[\x20-\x7e]{4}$/.test(item.tag) || typeof item.value !== 'number' || !Number.isFinite(item.value)))) {
    throw new DocumentFontAssetError('DOC_FONT_INVALID', '文档字体资源参数无效。')
  }
  const featureValues = value.features as string[] | undefined, variationValues = value.variations as Array<{ tag: string; value: number }> | undefined
  return { id: value.id, family: value.family.trim(), weight: value.weight, style: value.style, faceIndex: value.faceIndex, source: value.source, sha256: value.sha256,
    ...(typeof value.language === 'string' ? { language: value.language } : {}), ...(featureValues ? { features: [...featureValues] } : {}),
    ...(variationValues ? { variations: variationValues.map(item => ({ tag: item.tag, value: item.value })) } : {}) }
}
export function documentFontAssets(model: DocumentModel): DocumentFontAsset[] {
  const value = model.metadata?.[DOCUMENT_FONT_ASSETS_KEY]
  if (value === undefined) return []
  if (!record(value) || value.version !== 1 || !Array.isArray(value.assets) || value.assets.length > 256) throw new DocumentFontAssetError('DOC_FONT_INVALID', '文档字体目录格式无效。')
  const assets = value.assets.map(normalizeDocumentFontAsset), ids = new Set<string>(), slots = new Set<string>()
  let bytes = 0
  for (const asset of assets) {
    const slot = `${asset.family.toLocaleLowerCase('en-US')}\0${asset.style}\0${asset.weight}`
    if (ids.has(asset.id) || slots.has(slot)) throw new DocumentFontAssetError('DOC_FONT_DUPLICATE', '字体身份或同一字族的样式重复。')
    ids.add(asset.id); slots.add(slot); bytes += asset.source.length * 2
    if (bytes > 256 * 1024 * 1024) throw new DocumentFontAssetError('DOC_FONT_MEMORY_LIMIT', '文档字体目录超过256MiB预算。')
  }
  return assets
}
export function setDocumentFontAsset(model: DocumentModel, value: unknown): DocumentFontAsset {
  const asset = normalizeDocumentFontAsset(value), assets = documentFontAssets(model), slot = (item: DocumentFontAsset) => `${item.family.toLocaleLowerCase('en-US')}\0${item.style}\0${item.weight}`
  const index = assets.findIndex(item => item.id === asset.id || slot(item) === slot(asset))
  if (index >= 0) assets[index] = asset; else assets.push(asset)
  const candidate = { ...model, metadata: { ...model.metadata, [DOCUMENT_FONT_ASSETS_KEY]: { version: 1, assets } } }
  documentFontAssets(candidate)
  model.metadata ??= {}
  model.metadata[DOCUMENT_FONT_ASSETS_KEY] = { version: 1, assets } satisfies DocumentFontAssets
  return asset
}
export function removeDocumentFontAsset(model: DocumentModel, id: string): boolean {
  const assets = documentFontAssets(model), remaining = assets.filter(asset => asset.id !== id)
  if (remaining.length === assets.length) return false
  model.metadata ??= {}
  model.metadata[DOCUMENT_FONT_ASSETS_KEY] = { version: 1, assets: remaining } satisfies DocumentFontAssets
  return true
}
