import { isOleRasterType, type OleRasterType } from './office-ole-preview-contract'
import { sha256 } from '@noble/hashes/sha2.js'
import { cloneModel } from '../../domain/serialization'
import { canonicalDocumentCustomXmlPartName } from '../../domain/document-custom-xml'
import { OFFICE_NATIVE_EMBED_SOURCE_KEY, OFFICE_OLE_DRAWING, OFFICE_OLE_MAX_BYTES, OfficeOleError,
  normalizeOfficeOleFile, officeOleBase64Size, oleRecord, readOfficeOleOccurrence, type OfficeOleFile, type OfficeOleResource } from '../../domain/office-ole-attachment'
import { officeOleCarriers, officeOleNativeMetadata, type OfficeOleCarrier } from './office-ole-carriers'
import type { OfficeOleHostModel } from './office-ole-resource'
import { officeOleLegacyShapeTypes, officeOleRelationshipsFromFile, officeOleRelationshipsPart,
  officeOleRelationshipsXml, parseOfficeOleXml } from './office-ole-opc'

export interface OfficeOlePublicRelationship { id: string; relationshipType: string; target: string; external: boolean }
export interface OfficeOlePublicObject {
  id: string; hostPart: string; fileName?: string; subUnitId: string; drawingId: string; initialGeometry?: object
  shapeId: string; progId: string; relationshipId: string; external: boolean
  status: 'ready' | 'opaque' | 'missing' | 'external-unavailable'; rawFileId: string | null; fileId: string | null
  xml: string; relationships: OfficeOlePublicRelationship[]; parts: Record<string, string>
  legacy?: { hostPart: string; xml: string; shapeTypes: string[]; relationships: OfficeOlePublicRelationship[] }
  /** Local adapter retains part content types/relationships and occurrence identity.
   * The public fields above remain the fixed IOleObject contract. */
  officeStudio?: { version: 1; carrierId: string; nativeSource: Record<string, unknown>; occurrence: unknown }
}
const partFiles = new WeakMap<object, { data: string; file: OfficeOleFile }>()
const packages = [['package', 'packageFileIds'], ['legacyPackage', 'legacyPackageFileIds']] as const
const HASH = /^[a-f0-9]{64}$/u
export const OFFICE_OLE_XLSX_MIME = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'
export const OFFICE_OLE_DOCX_MIME = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document'
const COMPOUND_OBJECT_MIME = 'application/vnd.openxmlformats-officedocument.oleObject'
const editableFile = {
  workbook: { mime: OFFICE_OLE_XLSX_MIME, replacement: 'workbookReplacement' },
  document: { mime: OFFICE_OLE_DOCX_MIME, replacement: 'documentReplacement' },
} as const
export type OfficeOleEditableKind = keyof typeof editableFile
export interface OfficeOleEditablePart { kind: OfficeOleEditableKind; path: string; rawFileId: string; relationshipId: string; wrapped: boolean }
function record(value: unknown, message: string): Record<string, unknown> {
  const result = oleRecord(value)
  if (!result) throw new OfficeOleError('OLE_INVALID_SOURCE', message)
  return result
}
function text(value: unknown, message: string, maximum = 32768): string {
  if (typeof value !== 'string' || value.length > maximum || /[\u0000-\u0008\u000b\u000c\u000e-\u001f]/u.test(value))
    throw new OfficeOleError('OLE_INVALID_SOURCE', message)
  return value
}
function partName(value: unknown): string {
  const name = text(value, '附件 OPC 路径无效。')
  // Native OPC PartNames may be absolute. Resource-directory keys are relative;
  // strip only the package-root slash and keep the strict canonical validation.
  try { return canonicalDocumentCustomXmlPartName(name.startsWith('/') ? name.slice(1) : name) }
  catch {
    throw new OfficeOleError('OLE_INVALID_SOURCE', '附件 OPC 路径无效。')
  }
}
function fileReferences(value: unknown, resource?: OfficeOleResource): Record<string, string> {
  const raw = value === undefined ? {} : record(value, '附件 OPC 文件引用目录无效。')
  const references: Record<string, string> = {}
  for (const [path, id] of Object.entries(raw)) {
    const name = partName(path)
    if (typeof id !== 'string' || !HASH.test(id) || resource && !resource.files[id])
      throw new OfficeOleError('OLE_INVALID_REFERENCE', '附件 OPC 文件引用无效或缺少原文件。')
    Object.defineProperty(references, name, { value: id, writable: true, enumerable: true, configurable: true })
  }
  return references
}
function fileForPart(part: Record<string, unknown>): OfficeOleFile {
  const data = text(part.dataBase64, '附件 OPC part 缺少原始字节。', Math.ceil(16 * 1024 * 1024 / 3) * 4)
  const name = partName(part.partName).split('/').at(-1)
  const prior = partFiles.get(part)
  if (prior?.data === data && prior.file.name === name && prior.file.mimeType === part.contentType) return prior.file
  const size = officeOleBase64Size(data)
  if (size < 0 || size > 16 * 1024 * 1024)
    throw new OfficeOleError('OLE_INVALID_BYTES', '附件 OPC part 的 Base64 无效。')
  const hash = sha256.create()
  // Public getSnapshot is synchronous. Hash its immutable native parts in
  // bounded chunks; async export preparation uses the browser SHA-256 path.
  for (let offset = 0; offset < data.length; offset += 8192) {
    const chunk = atob(data.slice(offset, offset + 8192))
    hash.update(Uint8Array.from(chunk, character => character.charCodeAt(0)))
  }
  const digest = Array.from(hash.digest(), byte => byte.toString(16).padStart(2, '0')).join('')
  const file = normalizeOfficeOleFile({ name, mimeType: part.contentType,
    size, sha256: digest, dataBase64: data })
  partFiles.set(part, { data, file }); return file
}
/** Raw OLE wrappers, previews and dependency parts use the same SHA directory
 * as extracted original files. Native XML keeps its actual OPC graph. */
export function collectOfficeOleNativeFiles(metadata: Record<string, unknown>, files: Record<string, OfficeOleFile>, releaseBytes = false): void {
  const source = oleRecord(metadata[OFFICE_NATIVE_EMBED_SOURCE_KEY])
  if (!source || source.version !== 1 || source.nativePackageOnly === true) return
  for (const [field, references] of packages) {
    if (source[field] === undefined) continue
    const closure = record(source[field], '附件 OPC 依赖闭包无效。'), parts = closure.parts
    if (closure.version !== 1 || !Array.isArray(parts) || parts.length > 2048) throw new OfficeOleError('OLE_INVALID_SOURCE', '附件 OPC 依赖闭包版本或数量无效。')
    partName(closure.ownerPart)
    const refs = fileReferences(source[references])
    const seen = new Set<string>()
    publicRelationships(closure.relationships)
    for (const value of parts) {
      const part = record(value, '附件 OPC part 无效。'), name = partName(part.partName)
      if (seen.has(name.toLowerCase())) throw new OfficeOleError('OLE_INVALID_SOURCE', '附件 OPC part 路径重复。')
      seen.add(name.toLowerCase())
      if (part.relationships !== undefined) publicRelationships(part.relationships)
      if (part.dataBase64 !== undefined) {
        const file = fileForPart(part), existing = files[file.sha256]
        if (existing && (existing.size !== file.size || existing.dataBase64 !== undefined && existing.dataBase64 !== file.dataBase64))
          throw new OfficeOleError('OLE_FILE_CONFLICT', '附件原始 OPC part 与已有资源不一致。')
        files[file.sha256] = existing ? { ...existing, dataBase64: file.dataBase64 } : cloneModel(file)
        Object.defineProperty(refs, name, { value: file.sha256, writable: true, enumerable: true, configurable: true })
        if (releaseBytes) delete part.dataBase64
      } else if (!HASH.test(refs[name] ?? '') || !files[refs[name]!]) throw new OfficeOleError('OLE_MISSING_BYTES', '附件原始 OPC part 的文件引用缺失。')
    }
    source[references] = refs
  }
}
export function restoreOfficeOleNativeBytes(model: OfficeOleHostModel, resource: OfficeOleResource): void {
  for (const metadata of officeOleNativeMetadata(model)) {
    const source = oleRecord(metadata[OFFICE_NATIVE_EMBED_SOURCE_KEY])
    if (!source || source.nativePackageOnly === true) continue
    for (const [field, references] of packages) {
      const closure = oleRecord(source[field]), refs = oleRecord(source[references])
      if (!closure || !refs || !Array.isArray(closure.parts)) continue
      for (const value of closure.parts) {
        const part = record(value, '附件 OPC part 无效。'), id = refs[partName(part.partName)]
        const file = typeof id === 'string' ? resource.files[id] : undefined
        if (!file?.dataBase64) {
          if (file?.size === 0 && file.dataBase64 === '') { part.dataBase64 = ''; continue }
          throw new OfficeOleError('OLE_MISSING_BYTES', '附件 OPC part 尚未读取为可移植原文件。')
        }
        part.dataBase64 = file.dataBase64
      }
    }
    restorePublicOfficeOlePartRelationships(source, resource)
    for (const { mime, replacement: field } of Object.values(editableFile)) {
      const replacement = oleRecord(source[field])
      if (!replacement) continue
      const id = replacement.attachmentId, file = typeof id === 'string' ? resource.files[id] : undefined
      if (file?.mimeType !== mime || !file.dataBase64)
        throw new OfficeOleError('OLE_MISSING_BYTES', '缺少编辑后附件的原始字节。')
      replacement.dataBase64 = file.dataBase64
    }
  }
}
function publicRelationships(value: unknown): OfficeOlePublicRelationship[] {
  if (!Array.isArray(value) || value.length > 2048) throw new OfficeOleError('OLE_INVALID_SOURCE', '附件 OPC 关系无效。')
  const ids = new Set<string>()
  return value.map(item => {
    const link = record(item, '附件 OPC 关系无效。'), id = text(link.id, '附件 OPC 关系标识无效。', 4096)
    if (!id || ids.has(id) || typeof link.external !== 'boolean') throw new OfficeOleError('OLE_INVALID_SOURCE', '附件 OPC 关系标识或模式无效。')
    ids.add(id)
    return { id, relationshipType: text(link.relationshipType ?? link.kind, '附件 OPC 关系类型无效。', 4096),
      target: text(link.target, '附件 OPC 关系目标无效。'), external: link.external }
  })
}
function resolveTarget(owner: string, target: string): string {
  const parts = target.startsWith('/') ? [] : owner.split('/').slice(0, -1)
  for (const part of target.split('/')) {
    if (!part || part === '.') continue
    if (part === '..') { if (!parts.length) throw new OfficeOleError('OLE_INVALID_SOURCE', '附件 OPC 关系越过包根。'); parts.pop() }
    else parts.push(part)
  }
  return partName(parts.join('/'))
}

const officeRelationshipNamespaces = [
  'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
  'http://purl.oclc.org/ooxml/officeDocument/relationships',
]

/** Only the OLE object's own relationship identifies its raw file. A picture,
 * an unrelated child, or an external target must never substitute for it. */
export function officeOleRetainedPart(source: Record<string, unknown>) {
  if (source.nativePackageOnly !== true || source.linkedTarget !== undefined || typeof source.objectXml !== 'string') return
  const closure = oleRecord(source.package)
  if (closure?.version !== 1 || !Array.isArray(closure.parts) || closure.parts.length > 2048) return
  const xml = parseOfficeOleXml(source.objectXml), root = xml.documentElement
  if (!root) return
  const objects = xml.getElementsByTagNameNS('urn:schemas-microsoft-com:office:office', 'OLEObject')
  const sheet = root.localName === 'oleObject'
    && ['http://schemas.openxmlformats.org/spreadsheetml/2006/main', 'http://purl.oclc.org/ooxml/spreadsheetml/main'].includes(root.namespaceURI ?? '')
  const word = root.localName === 'object'
    && ['http://schemas.openxmlformats.org/wordprocessingml/2006/main', 'http://purl.oclc.org/ooxml/wordprocessingml/main'].includes(root.namespaceURI ?? '')
  const object = sheet ? root : word && objects.length === 1 ? objects.item(0) : undefined
  if (!object || object.getAttribute('Type') === 'Link' || object.hasAttribute('link')) return
  const ids = officeRelationshipNamespaces.map(namespace => object.getAttributeNS(namespace, 'id')).filter(Boolean)
  if (ids.length !== 1) return
  const link = publicRelationships(closure.relationships).find(entry => entry.id === ids[0])
  if (!link || link.external || !officeRelationshipNamespaces.some(namespace =>
    link.relationshipType === namespace + '/oleObject' || link.relationshipType === namespace + '/package')) return
  const path = resolveTarget(partName(closure.ownerPart), link.target)
  const matches = closure.parts.map(oleRecord).filter(item => item && partName(item.partName).toLowerCase() === path.toLowerCase())
  const part = matches.length === 1 ? matches[0] : undefined
  if (!part || typeof part.dataBase64 !== 'string' || typeof part.contentType !== 'string') return
  return { name: path.split('/').at(-1)!, mimeType: part.contentType, part, relationshipId: link.id }
}

export function officeOleRetainedFile(source: Record<string, unknown>) {
  const retained = officeOleRetainedPart(source)
  if (retained) return fileForPart(retained.part)
}

/** Match the native parser's occurrence and byte limits before serializing
 * expanded parts. Retained objects have no portable file directory to check. */
export function accountOfficeOleNativePackages(model: OfficeOleHostModel, budget: { objects: number; bytes: number }) {
  for (const metadata of officeOleNativeMetadata(model)) {
    const source = oleRecord(metadata[OFFICE_NATIVE_EMBED_SOURCE_KEY])
    if (!source) continue
    if (++budget.objects > 1024) throw new OfficeOleError('OLE_RESOURCE_LIMIT', '原生嵌入对象数量超过 1024。')
    for (const [field] of packages) {
      if (source[field] === undefined && field === 'legacyPackage') continue
      const closure = record(source[field], '原生附件缺少 OPC 依赖。')
      if (closure.version !== 1 || !Array.isArray(closure.parts) || closure.parts.length > 2048)
        throw new OfficeOleError('OLE_INVALID_SOURCE', '原生附件 OPC 闭包版本或数量无效。')
      const paths = new Set<string>(), targets = new Set<string>()
      const links = (owner: string, relationships: unknown) => {
        for (const link of publicRelationships(relationships)) {
          if (!link.external) targets.add(resolveTarget(owner, link.target).toLowerCase())
        }
      }
      links(partName(closure.ownerPart), closure.relationships)
      for (const entry of closure.parts) {
        const part = record(entry, '原生附件 OPC 部件无效。'), name = partName(part.partName)
        const key = name.toLowerCase()
        if (paths.has(key)) throw new OfficeOleError('OLE_INVALID_SOURCE', '原生附件 OPC 部件路径重复。')
        paths.add(key)
        if (part.relationships !== undefined) links(name, part.relationships)
        if (typeof part.dataBase64 !== 'string') throw new OfficeOleError('OLE_MISSING_BYTES', '原生附件缺少部件内容。')
        const size = officeOleBase64Size(part.dataBase64)
        if (size < 0) throw new OfficeOleError('OLE_INVALID_BYTES', '原生附件部件编码无效。')
        budget.bytes += size
        if (size > 16 * 1024 * 1024 || budget.bytes > 64 * 1024 * 1024)
          throw new OfficeOleError('OLE_RESOURCE_LIMIT', '原生附件超过单部件 16 MiB 或累计 64 MiB 的读取预算。')
      }
      for (const target of targets) if (!paths.has(target))
        throw new OfficeOleError('OLE_MISSING_BYTES', `原生附件缺少关系目标 ${target}。`)
    }
  }
}

export function officeOleEditablePart(carrier: OfficeOleCarrier, file: OfficeOleFile): OfficeOleEditablePart | undefined {
  const source = carrier.nativeSource
  const kind = file.mimeType === OFFICE_OLE_XLSX_MIME ? 'workbook' : file.mimeType === OFFICE_OLE_DOCX_MIME ? 'document' : undefined
  if (kind === undefined || carrier.occurrence.status !== 'ready' || source?.version !== 1
    || source.anchor !== undefined || source.linkedTarget !== undefined || typeof source.objectXml !== 'string') return
  const closure = oleRecord(source.package), references = oleRecord(source.packageFileIds)
  if (!closure || !references || !Array.isArray(closure.parts)) return
  const document = parseOfficeOleXml(source.objectXml)
  const object = carrier.kind === 'sheet' ? document.documentElement : document.getElementsByTagNameNS(
    'urn:schemas-microsoft-com:office:office', 'OLEObject').item(0)
  const relationshipId = object?.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id')
    || object?.getAttributeNS('http://purl.oclc.org/ooxml/officeDocument/relationships', 'id')
  const link = publicRelationships(closure.relationships).find(item => item.id === relationshipId)
  if (!link || link.external || !/\/(oleObject|package)$/u.test(link.relationshipType)) return
  const path = resolveTarget(partName(closure.ownerPart), link.target), rawFileId = references[path]
  if (typeof rawFileId !== 'string' || !HASH.test(rawFileId)) return
  const entry = closure.parts.map(oleRecord).find(part => part && partName(part.partName) === path)
  if (entry?.contentType === editableFile[kind].mime && rawFileId === file.sha256) return { kind, path, rawFileId, relationshipId: link.id, wrapped: false }
  const replacement = oleRecord(source[editableFile[kind].replacement])
  if (entry?.contentType === COMPOUND_OBJECT_MIME && rawFileId !== file.sha256
    && (!replacement || replacement.attachmentId === file.sha256 && replacement.relationshipId === link.id))
    return { kind, path, rawFileId, relationshipId: link.id, wrapped: true }
}

export function replaceOfficeOleEditablePart(carrier: OfficeOleCarrier, part: OfficeOleEditablePart, beforeId: string, afterId: string): void {
  const source = carrier.nativeSource!
  if (part.wrapped) {
    const field = editableFile[part.kind].replacement
    source[field] = { relationshipId: part.relationshipId, attachmentId: afterId,
      originalSha256: oleRecord(source[field])?.originalSha256 ?? beforeId }
  } else for (const [field, references] of packages) {
    const closure = oleRecord(source[field]), refs = oleRecord(source[references])
    if (refs?.[part.path] !== beforeId || !Array.isArray(closure?.parts)) continue
    for (const value of closure.parts) {
      const raw = oleRecord(value)
      if (raw && partName(raw.partName) === part.path) delete raw.dataBase64
    }
    refs[part.path] = afterId
  }
  carrier.metadata[OFFICE_OLE_DRAWING] = { ...carrier.occurrence, attachmentId: afterId }
}

export type BrowserPresentationType = 'image/png' | 'image/jpeg' | 'image/webp'
export type OfficeOlePresentationType = BrowserPresentationType | OleRasterType

/** Match the parser's VML owner. A nested shape has a separate presentation,
 * even when it appears before its parent's own imagedata element. */
function wordPreviewRelationship(document: ReturnType<typeof parseOfficeOleXml>): string | undefined {
  const office = 'urn:schemas-microsoft-com:office:office', vml = 'urn:schemas-microsoft-com:vml'
  const objects = document.getElementsByTagNameNS(office, 'OLEObject')
  const object = objects.length === 1 ? objects.item(0) : undefined
  if (!object || object.getAttribute('Type') === 'Link') return
  const key = object.getAttribute('ShapeID')
  const shapes = Array.from(document.getElementsByTagNameNS(vml, 'shape'))
  const shape = !key || shapes.length === 1 ? shapes[0]
    : shapes.find(item => item.getAttribute('id') === key || item.getAttributeNS(office, 'spid') === key)
  if (!shape) return
  const images = document.getElementsByTagNameNS(vml, 'imagedata')
  const other = new Set<string>()
  let selected: string | undefined
  for (let index = 0; index < images.length; index++) {
    const image = images.item(index)!
    let owner = image.parentElement
    while (owner && !(owner.namespaceURI === vml && owner.localName === 'shape')) owner = owner.parentElement
    const ids = [...officeRelationshipNamespaces.map(ns => image.getAttributeNS(ns, 'id')),
      image.getAttributeNS(office, 'relid')].filter((id): id is string => !!id)
    if (owner !== shape) {
      for (const id of ids) other.add(id)
    } else if (!selected && ids.length) {
      if (new Set(ids).size > 1) return
      selected = ids[0]
    }
  }
  if (selected && !other.has(selected)) return selected
}

function* officeOlePresentations(carrier: OfficeOleCarrier) {
  const source = carrier.nativeSource
  if (!source || typeof source.objectXml !== 'string') return
  const document = parseOfficeOleXml(source.objectXml)
  const object = carrier.kind === 'sheet' ? document.documentElement
    : document.getElementsByTagNameNS('urn:schemas-microsoft-com:office:office', 'OLEObject').item(0)
  if (!object || object.getAttribute('DrawAspect') === 'Icon' || object.getAttribute('dvAspect') === 'DVASPECT_ICON') return
  const preview = carrier.kind === 'document' ? wordPreviewRelationship(document) : undefined
  if (carrier.kind === 'document' && !preview) return
  for (const [field, references] of packages) {
    if (preview && field !== 'package') continue
    const closure = oleRecord(source[field]), refs = oleRecord(source[references])
    if (!closure || !refs || !Array.isArray(closure.parts)) continue
    const owner = partName(closure.ownerPart)
    const links = publicRelationships(closure.relationships)
    const imagePaths = new Set<string>()
    if (preview) {
      const link = links.find(item => item.id === preview)
      if (!link || link.external || !officeRelationshipNamespaces.some(ns => link.relationshipType === ns + '/image')) continue
      const key = resolveTarget(owner, link.target).toLowerCase()
      if (links.some(item => item !== link && !item.external && resolveTarget(owner, item.target).toLowerCase() === key)) continue
      imagePaths.add(key)
    } else {
      for (const link of links) if (!link.external && link.relationshipType.endsWith('/image')) imagePaths.add(resolveTarget(owner, link.target))
    }
    for (const raw of closure.parts) {
      const part = oleRecord(raw)
      if (!part || part.contentType !== 'image/png' && part.contentType !== 'image/jpeg' && part.contentType !== 'image/webp'
        && !isOleRasterType(part.contentType)) continue
      const path = partName(part.partName), id = refs[path]
      if (!imagePaths.has(preview ? path.toLowerCase() : path) || typeof id !== 'string') continue
      yield { id, part, refs, path, mimeType: part.contentType as OfficeOlePresentationType }
    }
  }
}

export function officeOleHasPngPresentation(carrier: OfficeOleCarrier): boolean {
  return officeOlePresentationTypes(carrier).includes('image/png')
}
export function officeOlePresentationTypes(carrier: OfficeOleCarrier): OfficeOlePresentationType[] {
  return [...new Set(Array.from(officeOlePresentations(carrier), entry => entry.mimeType))]
}

/** Preserve a user-authored fill or inline image when the underlying native
 * preview changes. Metafiles have a separate browser projection on reopen. */
export function officeOleDisplayMatches(carrier: OfficeOleCarrier, src: string, originals: readonly string[], files: Record<string, OfficeOleFile>): boolean {
  if (originals.some(id => {
    const original = files[id]
    return original?.dataBase64 && src === `data:${original.mimeType};base64,${original.dataBase64}`
  })) return true
  const projection = oleRecord(carrier.nativeSource?.previewProjection)
  if (!projection || typeof projection.original !== 'string' || !originals.includes(projection.original)
    || typeof projection.display !== 'string' || !HASH.test(projection.display)) return false
  const prefix = /^data:image\/(?:bmp|png|svg\+xml);base64,/u.exec(src)?.[0]
  if (!prefix || src.length > 4 * 1024 * 1024 + prefix.length) return false
  try {
    return fileForPart({ partName: 'preview.bmp', contentType: 'image/bmp', dataBase64: src.slice(prefix.length) }).sha256 === projection.display
  } catch { return false }
}

/** Update existing image relationships for objects displayed as content. */
export function replaceOfficeOlePresentation(carrier: OfficeOleCarrier, preview: OfficeOleFile): string[] {
  const replaced = new Set<string>()
  for (const { id, part, refs, path, mimeType } of officeOlePresentations(carrier)) {
    if (mimeType !== (preview.mimeType ?? 'image/png')) continue
    replaced.add(id)
    delete part.dataBase64
    refs[path] = preview.sha256
  }
  return [...replaced]
}

export function officeOleUsesFile(model: OfficeOleHostModel, fileId: string): boolean {
  return officeOleCarriers(model).some(carrier => carrier.occurrence.attachmentId === fileId)
    || officeOleNativeMetadata(model).some(metadata => {
      const source = oleRecord(metadata[OFFICE_NATIVE_EMBED_SOURCE_KEY])
      return packages.some(([, references]) => Object.values(oleRecord(source?.[references]) ?? {}).includes(fileId))
    })
}
function nativeLinks(value: unknown) {
  return publicRelationships(value).map(({ relationshipType, ...link }) => ({ ...link, kind: relationshipType }))
}
function publicPartFiles(source: Record<string, unknown>, resource: OfficeOleResource): Record<string, string> {
  const result = { ...fileReferences(source.packageFileIds, resource), ...fileReferences(source.legacyPackageFileIds, resource) }
  for (const [field] of packages) {
    const closure = oleRecord(source[field])
    if (!Array.isArray(closure?.parts)) continue
    for (const value of closure.parts) {
      const part = record(value, '附件 OPC part 无效。'), links = nativeLinks(part.relationships ?? [])
      if (!links.length) continue
      const name = officeOleRelationshipsPart(partName(part.partName))
      if (result[name]) continue
      const xml = officeOleRelationshipsXml(links), bytes = new TextEncoder().encode(xml)
      const binary: string[] = []
      for (let offset = 0; offset < bytes.length; offset += 8192) binary.push(String.fromCharCode(...bytes.subarray(offset, offset + 8192)))
      const file = fileForPart({ partName: name, contentType: 'application/vnd.openxmlformats-package.relationships+xml', dataBase64: btoa(binary.join('')) })
      const existing = resource.files[file.sha256]
      if (existing && existing.size !== file.size) throw new OfficeOleError('OLE_FILE_CONFLICT', '附件 OPC 关系文件与已有资源冲突。')
      resource.files[file.sha256] = existing ? { ...existing, dataBase64: file.dataBase64 } : file
      result[name] = file.sha256
    }
  }
  return result
}
/** Public IOleObject parts include actual .rels files. Rebuild the child graph
 * after remote bytes are materialized; the writer emits these typed relations. */
export function restorePublicOfficeOlePartRelationships(source: Record<string, unknown>, resource: OfficeOleResource): void {
  if (source.publicOleObject !== true) return
  for (const [field, references] of packages) {
    const closure = oleRecord(source[field])
    if (!closure || !Array.isArray(closure.parts)) continue
    const refs = fileReferences(source[references], resource)
    for (const value of closure.parts) {
      const part = record(value, '附件 OPC part 无效。'), name = partName(part.partName), relationId = refs[officeOleRelationshipsPart(name)]
      if (!relationId) continue
      const relationships = officeOleRelationshipsFromFile(resource.files[relationId]!)
      if (relationships !== undefined) {
        for (const relationship of relationships) if (!relationship.external && !refs[resolveTarget(name, relationship.target)])
          throw new OfficeOleError('OLE_MISSING_BYTES', '附件子 part 的 OPC 关系缺少实际依赖。')
        part.relationships = relationships
      }
    }
  }
}
export function publicOfficeOleObjects(model: OfficeOleHostModel, resource: OfficeOleResource): Record<string, OfficeOlePublicObject> {
  const objects: Record<string, OfficeOlePublicObject> = Object.create(null)
  for (const carrier of officeOleCarriers(model)) {
    if (carrier.nativeSource?.nativePackageOnly === true) continue
    const metadata = cloneModel(carrier.metadata)
    collectOfficeOleNativeFiles(metadata, resource.files)
    const source = oleRecord(metadata[OFFICE_NATIVE_EMBED_SOURCE_KEY]), occurrence = carrier.occurrence
    if (!source) continue
    const closure = record(source.package, '附件缺少原始 OPC 依赖闭包。'), hostPart = partName(closure.ownerPart)
    const relationships = publicRelationships(closure.relationships)
    const relation = relationships.find(link => /\/(?:oleObject|package)$/u.test(link.relationshipType))
    const parts = publicPartFiles(source, resource)
    const rawFileId = relation && !relation.external ? parts[resolveTarget(hostPart, relation.target)] ?? null : null
    const nativeSource = cloneModel(source)
    for (const { replacement: field } of Object.values(editableFile)) {
      const replacement = oleRecord(nativeSource[field])
      if (replacement) delete replacement.dataBase64
    }
    for (const [field] of packages) {
      const value = oleRecord(nativeSource[field])
      if (Array.isArray(value?.parts)) for (const part of value.parts) delete record(part, '附件 OPC part 无效。').dataBase64
    }
    const object: OfficeOlePublicObject = { id: carrier.id, hostPart, subUnitId: carrier.kind === 'sheet' ? carrier.sheetId : model.id!,
      drawingId: carrier.kind === 'sheet' ? carrier.id : carrier.imageId ?? carrier.id,
      shapeId: String(source.nativeShapeId ?? source.nativeObjectShapeId ?? ''), progId: String(source.program ?? ''), relationshipId: relation?.id ?? '',
      external: typeof source.linkedTarget === 'string', status: source.publicStatus === 'missing' && !occurrence.attachmentId ? 'missing' : occurrence.status, rawFileId, fileId: occurrence.attachmentId ?? null,
      xml: text(source.objectXml, '附件缺少原始对象 XML。', 16 * 1024 * 1024), relationships, parts,
      ...(occurrence.fileName !== undefined ? { fileName: occurrence.fileName } : {}),
      ...(carrier.kind === 'sheet' ? { initialGeometry: cloneModel(carrier.shape.geometry) } : {}),
      officeStudio: { version: 1, carrierId: carrier.id, nativeSource, occurrence: cloneModel(occurrence) } }
    const legacy = oleRecord(source.legacyPackage)
    if (legacy && typeof source.legacyDrawingXml === 'string') object.legacy = { hostPart: partName(legacy.ownerPart),
      xml: source.legacyDrawingXml, shapeTypes: officeOleLegacyShapeTypes(source.legacyDrawingXml), relationships: publicRelationships(legacy.relationships) }
    objects[object.id] = object
  }
  return objects
}
export function normalizeOfficeOlePublicObjects(value: unknown, resource: OfficeOleResource): Record<string, OfficeOlePublicObject> {
  if (value === undefined) return {}
  const raw = record(value, '公开附件对象目录无效。'), objects: Record<string, OfficeOlePublicObject> = Object.create(null)
  if (Object.keys(raw).length > 10000) throw new OfficeOleError('OLE_RESOURCE_LIMIT', '公开附件对象数量超过预算。')
  for (const [id, input] of Object.entries(raw)) {
    const row = record(input, '公开附件对象无效。')
    if (row.id !== id || !id || !['ready', 'opaque', 'missing', 'external-unavailable'].includes(String(row.status))
      || typeof row.external !== 'boolean') throw new OfficeOleError('OLE_INVALID_SOURCE', '公开附件对象身份或状态无效。')
    const refs = fileReferences(row.parts, resource)
    for (const field of ['rawFileId', 'fileId'] as const) if (row[field] !== null && (typeof row[field] !== 'string' || !resource.files[String(row[field])]))
      throw new OfficeOleError('OLE_MISSING_BYTES', '公开附件原文件引用无效。')
    const result = cloneModel(row) as unknown as OfficeOlePublicObject
    for (const field of ['subUnitId', 'drawingId', 'shapeId', 'progId', 'relationshipId'] as const) text(row[field], '公开附件字段无效。')
    result.hostPart = partName(row.hostPart); result.xml = text(row.xml, '公开附件 XML 无效。', 16 * 1024 * 1024)
    result.parts = refs
    result.relationships = publicRelationships(row.relationships)
    if (row.fileName !== undefined) text(row.fileName, '公开附件名称无效。', 4096)
    if (row.legacy !== undefined) {
      const legacy = record(row.legacy, '公开附件 VML 来源无效。')
      if (!Array.isArray(legacy.shapeTypes) || legacy.shapeTypes.some(item => typeof item !== 'string')) throw new OfficeOleError('OLE_INVALID_SOURCE', '公开附件 VML 类型无效。')
      result.legacy = { hostPart: partName(legacy.hostPart), xml: text(legacy.xml, '公开附件 VML 无效。', 16 * 1024 * 1024),
        shapeTypes: [...legacy.shapeTypes] as string[], relationships: publicRelationships(legacy.relationships) }
    }
    if (row.officeStudio !== undefined) {
      const extension = record(row.officeStudio, '附件本地适配来源无效。'), source = record(extension.nativeSource, '附件本地原生来源无效。')
      if (extension.version !== 1 || extension.carrierId !== id || source.version !== 1)
        throw new OfficeOleError('OLE_INVALID_SOURCE', '附件本地适配来源身份无效。')
      if (!readOfficeOleOccurrence({ [OFFICE_OLE_DRAWING]: extension.occurrence }))
        throw new OfficeOleError('OLE_INVALID_DRAWING', '附件本地适配对象记录无效。')
      for (const [, references] of packages) if (source[references] !== undefined) fileReferences(source[references], resource)
    }
    objects[id] = result
  }
  return objects
}
/** Native sources are rebound to the displayed carrier; no source Unit is
 * needed once its selected dependency directory has been copied. */
export function bindOfficeOlePublicObject(carrier: OfficeOleCarrier, object: OfficeOlePublicObject, resource: OfficeOleResource): void {
  const extension = object.officeStudio
  if (extension) {
    if (extension.version !== 1 || extension.carrierId !== object.id || !oleRecord(extension.nativeSource)) throw new OfficeOleError('OLE_INVALID_SOURCE', '附件本地适配来源身份无效。')
    carrier.metadata[OFFICE_NATIVE_EMBED_SOURCE_KEY] = cloneModel(extension.nativeSource)
    carrier.metadata[OFFICE_OLE_DRAWING] = cloneModel(extension.occurrence)
    readOfficeOleOccurrence(carrier.metadata)
  } else {
    carrier.metadata[OFFICE_OLE_DRAWING] = { ...readOfficeOleOccurrence(carrier.metadata), version: 1, status: object.status === 'missing' ? 'opaque' : object.status,
      ...(object.fileId ? { attachmentId: object.fileId } : {}), ...(object.fileName !== undefined ? { fileName: object.fileName } : {}) }
    const parts = Object.entries(object.parts).filter(([path]) => !/\/_rels\/[^/]+\.rels$/iu.test(path)).map(([partName, id]) => {
      const file = resource.files[id]!
      const relationId = object.parts[officeOleRelationshipsPart(partName)]
      return { partName, contentType: file.mimeType, ...(file.dataBase64 !== undefined ? { dataBase64: file.dataBase64 } : {}),
        relationships: relationId ? officeOleRelationshipsFromFile(resource.files[relationId]!) ?? [] : [] }
    })
    const source: Record<string, unknown> = { version: 1, objectXml: object.xml, program: object.progId,
      nativeShapeId: object.shapeId, publicOleObject: true, publicStatus: object.status,
      package: { version: 1, ownerPart: object.hostPart, relationships: nativeLinks(object.relationships), parts },
      packageFileIds: { ...object.parts } }
    if (object.external) source.linkedTarget = object.relationships.find(link => link.id === object.relationshipId)?.target ?? ''
    if (object.legacy) {
      const legacy = parseLegacyObjectXml(object.legacy)
      source.legacyDrawingXml = legacy
      source.legacyPackage = { version: 1, ownerPart: object.legacy.hostPart, relationships: nativeLinks(object.legacy.relationships), parts: cloneModel(parts) }
      source.legacyPackageFileIds = { ...object.parts }
    }
    restorePublicOfficeOlePartRelationships(source, resource)
    carrier.metadata[OFFICE_NATIVE_EMBED_SOURCE_KEY] = source
  }
}
function parseLegacyObjectXml(legacy: NonNullable<OfficeOlePublicObject['legacy']>): string {
  const existing = new Set(officeOleLegacyShapeTypes(legacy.xml))
  const missing = legacy.shapeTypes.filter(source => !existing.has(source))
  if (!missing.length) return legacy.xml
  // Each type is a complete standalone XML fragment; keeping it inside a VML
  // root lets the existing native writer register types before their shapes.
  return `<xml xmlns:v="urn:schemas-microsoft-com:vml">${missing.join('')}${legacy.xml.replace(/^\s*<\?xml[^?]*\?>/u, '')}</xml>`
}
export function assertOfficeOlePublicResourceBytes(resource: unknown): string {
  const value = JSON.stringify(resource)
  if (new TextEncoder().encode(value).byteLength > OFFICE_OLE_MAX_BYTES) throw new OfficeOleError('OLE_RESOURCE_LIMIT', '公开附件资源超过 50 MiB（含 XML/JSON/Base64）。')
  return value
}
