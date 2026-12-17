import { DocBlockType } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentModel, DocumentParagraphStyle } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { equivalentModelData } from '../../../platform/commands/model-equivalence'
import { sameDocumentBlockHost } from './document-block-host'
import { documentId } from './document-model'
import { documentRevisionTargets, documentRevisionTargetBlock, type DocumentRevisionActor } from './document-revisions'

/** Authored paragraph properties are retained independently of text, anchors,
 * source inlines and layout caches. They can be restored after later typing. */
export interface DocumentParagraphFormat {
  type: DocumentBlock['type']
  level: DocumentBlock['level']
  style: DocumentParagraphStyle
  metadata: Record<string, unknown>
  sourceFormat?: unknown
  rootSourceFormat?: unknown
  publicStyle?: unknown
  nativeTabs?: unknown
}

export interface DocumentParagraphFormatRevision {
  id: string
  kind: 'formatting'
  blockId: string
  author: string
  authorId?: string
  /** Native ONLYOFFICE author identity is provenance and grants no editing rights. */
  sourceAuthorId?: string
  date?: string
  before: DocumentParagraphFormat
}

const fields = ['namedStyleType', 'style', 'documentParagraphBorderSource', 'officeParagraphSpacingSource',
  'univerParagraphPaginationResolution', 'univerBodyParagraphMarkTextStyle', 'headingCollapsed',
  'officeParagraphStyleBaseline', 'officeStoryParagraphStyleBaseline', 'officeParagraphSemanticBaseline',
  'officeStoryParagraphFormatCleared'] as const
const object = (value: unknown): Record<string, unknown> => value && typeof value === 'object' && !Array.isArray(value)
  ? value as Record<string, unknown> : {}

export function documentParagraphFormat(block: DocumentBlock): DocumentParagraphFormat {
  const metadata = Object.fromEntries(fields.flatMap(key => block.metadata[key] === undefined ? [] : [[key, block.metadata[key]]]))
  const source = object(block.metadata.source), details = object(source.details)
  const paragraph = object(object(block.metadata.univerBodyParagraphSource).paragraph)
  return cloneModel({ type: block.type, level: block.level, style: block.style, metadata,
    ...(details.sourceFormat === undefined ? {} : { sourceFormat: details.sourceFormat }),
    ...(source.sourceFormat === undefined ? {} : { rootSourceFormat: source.sourceFormat }),
    ...(details.officeParagraphTabs === undefined ? {} : { nativeTabs: details.officeParagraphTabs }),
    ...(paragraph.paragraphStyle === undefined ? {} : { publicStyle: paragraph.paragraphStyle }) })
}

export function applyDocumentParagraphFormat(block: DocumentBlock, value: DocumentParagraphFormat): void {
  validateDocumentParagraphFormat(value)
  block.type = value.type; block.level = value.level; block.style = cloneModel(value.style)
  const metadata = { ...block.metadata }
  for (const key of fields) {
    if (value.metadata[key] === undefined) delete metadata[key]
    else metadata[key] = cloneModel(value.metadata[key])
  }
  const source = object(metadata.source), details = { ...object(source.details) }
  if (value.sourceFormat === undefined) delete details.sourceFormat
  else details.sourceFormat = cloneModel(value.sourceFormat)
  if (value.nativeTabs === undefined) delete details.officeParagraphTabs
  else details.officeParagraphTabs = cloneModel(value.nativeTabs)
  const restoredSource: Record<string, unknown> = { ...source }
  if (source.details !== undefined || value.sourceFormat !== undefined || value.nativeTabs !== undefined) restoredSource.details = details
  if (value.rootSourceFormat === undefined) delete restoredSource.sourceFormat
  else restoredSource.sourceFormat = cloneModel(value.rootSourceFormat)
  if (Object.keys(source).length || value.sourceFormat !== undefined || value.rootSourceFormat !== undefined) metadata.source = restoredSource
  const publicSource = object(metadata.univerBodyParagraphSource), paragraph = { ...object(publicSource.paragraph) }
  if (value.publicStyle === undefined) delete paragraph.paragraphStyle
  else paragraph.paragraphStyle = cloneModel(value.publicStyle)
  if (publicSource.paragraph !== undefined || value.publicStyle !== undefined) metadata.univerBodyParagraphSource = { ...publicSource, version: 1, paragraph }
  delete metadata.html
  block.metadata = metadata
}

export function validateDocumentParagraphFormat(value: DocumentParagraphFormat): void {
  if (!value || !['paragraph', 'heading'].includes(value.type) || typeof value.level !== 'number'
    || !Number.isInteger(value.level) || value.level < 0 || value.level > 8
    || !value.style || Array.isArray(value.style) || typeof value.style !== 'object'
    || !value.metadata || Array.isArray(value.metadata) || typeof value.metadata !== 'object'
    || Object.keys(value.metadata).some(key => !fields.some(field => field === key))
    || Object.keys(value).some(key => !['type', 'level', 'style', 'metadata', 'sourceFormat', 'rootSourceFormat', 'publicStyle', 'nativeTabs'].includes(key))) throw new TypeError('段落格式修订的原属性无效。')
}

export function validateDocumentParagraphFormatRevision(change: DocumentParagraphFormatRevision): void {
  if (!change || change.kind !== 'formatting' || typeof change.id !== 'string' || !change.id.trim()
    || typeof change.blockId !== 'string' || !change.blockId.trim() || typeof change.author !== 'string'
    || new TextEncoder().encode(change.author).length > 1024 || /\p{Cc}/u.test(change.author)
    || change.authorId !== undefined && (typeof change.authorId !== 'string' || !change.authorId.trim())
    || change.sourceAuthorId !== undefined && (typeof change.sourceAuthorId !== 'string' || !change.sourceAuthorId.trim()
      || new TextEncoder().encode(change.sourceAuthorId).length > 1024 || /\p{Cc}/u.test(change.sourceAuthorId))
    || change.date !== undefined && (typeof change.date !== 'string' || new TextEncoder().encode(change.date).length > 64 || /\p{Cc}/u.test(change.date))) {
    throw new TypeError('段落格式修订的身份、作者或日期无效。')
  }
  validateDocumentParagraphFormat(change.before)
}

export function supportsDocumentParagraphFormatRevision(block: DocumentBlock): boolean {
  return (block.type === DocBlockType.Paragraph || block.type === DocBlockType.Heading) && !block.children?.length && !block.columns
    && !block.sectionBreak && !block.list && !block.checklist && !block.metadata.codeBlock
}

/** One native pPrChange owns the original property set. Further edits update
 * the current paragraph while retaining that original decision and author. */
export function reconcileDocumentParagraphFormats(before: DocumentModel, after: DocumentModel,
  previous: readonly DocumentParagraphFormatRevision[], tracking: boolean, actor: DocumentRevisionActor): DocumentParagraphFormatRevision[] {
  const source = documentRevisionTargets(before), targets = documentRevisionTargets(after)
  const pending = new Map<string, DocumentParagraphFormatRevision>(), ids = new Set<string>()
  for (const revision of previous) {
    validateDocumentParagraphFormatRevision(revision)
    const old = source.get(revision.blockId), current = targets.get(revision.blockId)
    if (!revision.id || ids.has(revision.id) || pending.has(revision.blockId) || !old || !current
      || !sameDocumentBlockHost(old.host, current.host)) throw new RangeError('待定段落格式修订的宿主已失效。')
    ids.add(revision.id); pending.set(revision.blockId, revision)
  }
  for (const [blockId, target] of targets) {
    const old = source.get(blockId)
    if (!old || !sameDocumentBlockHost(old.host, target.host)) continue
    const original = documentRevisionTargetBlock(before, old), current = documentRevisionTargetBlock(after, target)
    if (!original || !current) continue
    const existing = pending.get(blockId)
    if (existing && !supportsDocumentParagraphFormatRevision(current)) throw new RangeError('段落格式修订不能丢失其属性宿主。')
    if (!tracking || !supportsDocumentParagraphFormatRevision(original) || !supportsDocumentParagraphFormatRevision(current)) continue
    const originalFormat = documentParagraphFormat(original), currentFormat = documentParagraphFormat(current)
    if (equivalentModelData(originalFormat, currentFormat)) continue
    if (existing) {
      if (equivalentModelData(existing.before, currentFormat)) pending.delete(blockId)
    } else pending.set(blockId, { id: documentId('format-revision'), kind: 'formatting', blockId,
      author: actor.author || actor.userId, authorId: actor.userId, date: actor.date ?? new Date().toISOString(), before: originalFormat })
  }
  return [...pending.values()]
}
