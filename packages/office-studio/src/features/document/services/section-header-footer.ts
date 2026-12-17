import { DocBlockType } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentModel, DocumentPageField, DocumentSectionHeaderFooter } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { documentStructuredChildContainers } from '../model/document-structural-blocks'
import { documentDefaultStyle } from '../model/document-default-style'
import { resolveDocumentPageFieldResult } from '../model/document-page-field-result'
import { DOCUMENT_STORY_KEYS, documentStoryDefaultStyle, documentStoryFieldCache, documentStoryTextEdit, editDocumentStoryLocks, editDocumentStoryParagraphs, isDocumentTextBoundary, validateDocumentStoryContent, validateDocumentStoryLocks } from '../model/document-story'
import { replaceDocumentRunRange } from '../model/document-run-range'
import { replaceStoryRange, storyBuffer } from './story-editor'
import { assertDocumentStoryLocksPreserved } from './document-story-locks'
import { replaceSectionStory, sameSectionStory, sectionStoryLinks, sectionStoryLinkedToPrevious, validateSectionStoryLinkMap } from '../model/document-section-stories'
import { documentStoryDisplayToInputOffset, documentStoryLiteralToDisplayOffset, projectDocumentSectionStories, projectDocumentStoryBlocks } from '../model/document-story-blocks'
import { reconcileDocumentEmbeddedEdits } from './document-embedded-edits'
import { applyDocumentBlockHostModel, documentModelForBlockHost } from './document-block-host'
import { applyDocumentStoryBlockEdit, applyDocumentStoryBlockFormat, applyDocumentStoryLiteralEdit, applyDocumentStoryPageFields,
  type DocumentStoryBlockEdit, type DocumentStoryBlockFormat } from './document-story-block-edit'
import { validateDocumentContentControlRanges } from './content-controls'
import type { DocumentPermissionContext } from '../permissions/document-permissions'

export { sectionStoryLinkedToPrevious } from '../model/document-section-stories'

export const DEFAULT_DOCUMENT_SECTION_ID = 'first'

export const EMPTY_SECTION_HEADER_FOOTER: DocumentSectionHeaderFooter = {
  header: '',
  footer: '',
  firstPageHeader: '',
  firstPageFooter: '',
  evenPageHeader: '',
  evenPageFooter: '',
  differentFirstPage: false,
  differentOddEven: false,
  linkToPrevious: false,
}

export interface SectionHeaderFooterPatch extends Partial<DocumentSectionHeaderFooter> {
  /** Transient replay plans from the legacy input bridge; never stored in section data. */
  blockEdits?: Partial<Record<DocumentPageField['story'], DocumentStoryBlockEdit>>
  blockFormats?: Partial<Record<DocumentPageField['story'], DocumentStoryBlockFormat>>
}

// ONLYOFFICE sdkjs 9d213886, word/Editor/StructuredDocumentTags/BlockLevel.js:
// GetAllSectPrParagraphs delegates to the owned content. Structural body
// wrappers likewise retain section markers in their author order. Table
// cells and auxiliary stories have separate flows and cannot create body sections.
function* sectionBodyBlocks(blocks: readonly DocumentBlock[]): Generator<DocumentBlock> {
  for (const block of blocks) {
    yield block
    for (const children of documentStructuredChildContainers(block)) yield* sectionBodyBlocks(children)
  }
}

export function documentSectionIds(model: DocumentModel): string[] {
  const ids = [DEFAULT_DOCUMENT_SECTION_ID]
  for (const block of sectionBodyBlocks(model.blocks)) if (block.type === DocBlockType.SectionBreak) ids.push(block.id)
  return ids
}

export function applySectionHeaderFooter(
  model: DocumentModel,
  sectionId: string,
  patch: SectionHeaderFooterPatch,
  context: DocumentPermissionContext = { documentId: model.id ?? '', userId: 'local-user' },
): void {
  const sectionIds = documentSectionIds(model)
  const sectionIndex = sectionIds.indexOf(sectionId)
  if (sectionIndex < 0) throw new RangeError(`Unknown document section: ${sectionId}`)
  if (!patch || typeof patch !== 'object' || Array.isArray(patch)) throw new TypeError('Invalid section header/footer patch')
  const allowedKeys = [...Object.keys(EMPTY_SECTION_HEADER_FOOTER), 'storyContent', 'pageFields', 'storyLinkToPrevious', 'blockEdits', 'blockFormats']
  if (Object.keys(patch).some(key => !allowedKeys.includes(key))) throw new TypeError('Unknown section header/footer patch key')
  if (patch.linkToPrevious !== undefined && typeof patch.linkToPrevious !== 'boolean') throw new TypeError('Invalid section linkToPrevious')
  validateSectionStoryLinkMap(patch.storyLinkToPrevious)
  if (sectionIndex === 0 && (patch.linkToPrevious === true || Object.values(patch.storyLinkToPrevious ?? {}).some(linked => linked))) {
    throw new RangeError('The first section cannot link to a previous section')
  }
  if (patch.storyContent !== undefined && (!patch.storyContent || typeof patch.storyContent !== 'object' || Array.isArray(patch.storyContent))) throw new TypeError('Invalid section story formatting')
  if (Object.keys(patch.storyContent ?? {}).some(key => !DOCUMENT_STORY_KEYS.some(story => story === key))) throw new TypeError('Unknown section story formatting key')
  if (patch.blockEdits !== undefined && (!patch.blockEdits || typeof patch.blockEdits !== 'object' || Array.isArray(patch.blockEdits)
    || Object.keys(patch.blockEdits).some(key => !DOCUMENT_STORY_KEYS.some(story => story === key)))) throw new TypeError('Invalid section block edit plan')
  if (patch.blockFormats !== undefined && (!patch.blockFormats || typeof patch.blockFormats !== 'object' || Array.isArray(patch.blockFormats)
    || Object.keys(patch.blockFormats).some(key => !DOCUMENT_STORY_KEYS.some(story => story === key)))) throw new TypeError('Invalid section block format plan')
  const current = resolveSectionHeaderFooter(model, sectionId)
  const links = sectionStoryLinks(current)
  if (patch.linkToPrevious !== undefined) for (const story of DOCUMENT_STORY_KEYS) links[story] = patch.linkToPrevious
  Object.assign(links, patch.storyLinkToPrevious)
  const { blockEdits, blockFormats, ...authorPatch } = patch
  const next: DocumentSectionHeaderFooter = { ...cloneModel(current), ...cloneModel(authorPatch), linkToPrevious: DOCUMENT_STORY_KEYS.every(story => links[story]) }
  const work = cloneModel(model), replayed = new Set<DocumentPageField['story']>()
  const replay = (story: DocumentPageField['story'], request: DocumentStoryBlockEdit) => {
    const host = { kind: 'story' as const, sectionId, story }
    const scoped = documentModelForBlockHost(work, host, true)
    const source = resolveSectionHeaderFooter(work, sectionId).storyContent?.[story]
    if (!source?.blocks) throw new RangeError('页眉页脚块编辑缺少对应的来源块树。')
    applyDocumentStoryBlockEdit(scoped, source, story, request)
    applyDocumentBlockHostModel(work, host, scoped)
    const updated = resolveSectionHeaderFooter(work, sectionId), content = updated.storyContent?.[story]
    if (!content) throw new RangeError('页眉页脚块编辑没有发布真实内容区。')
    next.storyContent ??= {}
    next.storyContent[story] = content
    next[story] = updated[story]
    next.pageFields = [...(next.pageFields ?? []).filter(field => field.story !== story), ...(updated.pageFields ?? []).filter(field => field.story === story)]
    replayed.add(story)
  }
  if (current.storyLinkToPrevious !== undefined || patch.storyLinkToPrevious !== undefined) next.storyLinkToPrevious = { ...links }
  else delete next.storyLinkToPrevious
  for (const key of ['header', 'footer', 'firstPageHeader', 'firstPageFooter', 'evenPageHeader', 'evenPageFooter'] as const) {
    if (typeof next[key] !== 'string') throw new TypeError(`Invalid section ${key}`)
  }
  for (const key of ['differentFirstPage', 'differentOddEven', 'linkToPrevious'] as const) {
    if (typeof next[key] !== 'boolean') throw new TypeError(`Invalid section ${key}`)
  }
  next.storyContent = { ...cloneModel(current.storyContent ?? {}), ...cloneModel(patch.storyContent ?? {}) }
  for (const key of ['header', 'footer', 'firstPageHeader', 'firstPageFooter', 'evenPageHeader', 'evenPageFooter'] as const) {
    const planned = blockEdits?.[key]
    if (planned) replay(key, planned)
    const format = blockFormats?.[key]
    if (format) {
      if (planned) throw new TypeError('同一页眉页脚补丁不能同时重放独立的文字和格式来源。')
      const host = { kind: 'story' as const, sectionId, story: key }, scoped = documentModelForBlockHost(work, host, true)
      const source = resolveSectionHeaderFooter(work, sectionId).storyContent?.[key]
      if (!source?.blocks) throw new RangeError('页眉页脚格式缺少真实块来源。')
      applyDocumentStoryBlockFormat(scoped, source, format, context)
      applyDocumentBlockHostModel(work, host, scoped)
      const updated = resolveSectionHeaderFooter(work, sectionId)
      next.storyContent[key] = updated.storyContent![key]
      next[key] = updated[key]
      next.pageFields = [...(next.pageFields ?? []).filter(field => field.story !== key), ...(updated.pageFields ?? []).filter(field => field.story === key)]
      replayed.add(key)
    }
    const content = next.storyContent[key]
    if (content !== undefined && !replayed.has(key) && next[key] !== current[key] && !Object.hasOwn(patch.storyContent ?? {}, key)) {
      const { start: from, end: to, text: insert } = documentStoryTextEdit(current[key], next[key])
      if (content.paragraphs.some(paragraph => paragraph.metadata?.contentLocked === true && from <= paragraph.endOffset && to >= paragraph.startOffset)) throw new Error('页眉页脚包含已锁定内容。')
      if (content.blocks !== undefined) {
        const projection = projectDocumentStoryBlocks(content)
        if (projection.fields.length) {
          const host = { kind: 'story' as const, sectionId, story: key }, scoped = documentModelForBlockHost(work, host, true)
          applyDocumentStoryLiteralEdit(scoped, content, key, from, to, insert)
          applyDocumentBlockHostModel(work, host, scoped)
          const updated = resolveSectionHeaderFooter(work, sectionId)
          next.storyContent[key] = updated.storyContent![key]
          next[key] = updated[key]
          next.pageFields = [...(next.pageFields ?? []).filter(field => field.story !== key), ...(updated.pageFields ?? []).filter(field => field.story === key)]
          replayed.add(key)
        } else {
          const start = documentStoryDisplayToInputOffset(projection, documentStoryLiteralToDisplayOffset(projection, from))
          const end = documentStoryDisplayToInputOffset(projection, documentStoryLiteralToDisplayOffset(projection, to))
          const replacement = replaceStoryRange(current, key, start, end, insert, model)
          const plan = replacement.blockEdits?.[key]
          if (!plan) throw new RangeError('页眉页脚文字替换没有产生真实块编辑。')
          replay(key, plan)
        }
      } else next.storyContent[key] = {
        ...content,
        runs: replaceDocumentRunRange(content.runs, from, to, insert, documentStoryDefaultStyle(model).text),
        paragraphs: editDocumentStoryParagraphs(content.paragraphs, current[key], from, to, insert),
      }
    }
    const prepared = next.storyContent[key]
    if (prepared !== undefined) {
      validateDocumentStoryContent(prepared, next[key])
      next.storyContent[key] = { ...prepared, runs: prepared.runs.map(run => ({ ...run, ...(run.metadata ? { metadata: { ...run.metadata } } : {}) })),
        paragraphs: prepared.paragraphs.map(paragraph => ({ ...paragraph, style: { ...paragraph.style }, ...(paragraph.metadata ? { metadata: { ...paragraph.metadata } } : {}) })),
        ...(prepared.locks ? { locks: prepared.locks.map(lock => ({ ...lock })) } : {}), ...(prepared.metadata ? { metadata: { ...prepared.metadata } } : {}) }
    }
  }
  if (patch.pageFields !== undefined) for (const story of DOCUMENT_STORY_KEYS) {
    if (replayed.has(story) || !next.storyContent?.[story]?.blocks) continue
    const previous = current.pageFields?.filter(field => field.story === story) ?? [], requested = patch.pageFields.filter(field => field.story === story)
    if (JSON.stringify(previous) === JSON.stringify(requested)) continue
    const host = { kind: 'story' as const, sectionId, story }, scoped = documentModelForBlockHost(work, host, true)
    const source = resolveSectionHeaderFooter(work, sectionId).storyContent![story]!
    applyDocumentStoryPageFields(scoped, source, story, requested)
    applyDocumentBlockHostModel(work, host, scoped)
    const updated = resolveSectionHeaderFooter(work, sectionId)
    next.storyContent[story] = updated.storyContent![story]
    next[story] = updated[story]
    next.pageFields = [...(next.pageFields ?? []).filter(field => field.story !== story), ...(updated.pageFields ?? []).filter(field => field.story === story)]
  }
  if (!Object.hasOwn(patch, 'pageFields')) {
    next.pageFields = next.pageFields?.map(field => {
      if (field.offset === undefined || next[field.story] === current[field.story] || next.storyContent?.[field.story]?.blocks !== undefined) return field
      const edit = documentStoryTextEdit(current[field.story], next[field.story])
      return { ...field, offset: field.offset >= edit.end ? field.offset + edit.text.length - (edit.end - edit.start)
        : field.offset > edit.start ? edit.start + edit.text.length : field.offset }
    })
  }
  if (!Object.keys(next.storyContent).length) delete next.storyContent
  if (next.pageFields !== undefined && (!Array.isArray(next.pageFields) || next.pageFields.some(field =>
    !['header', 'footer', 'firstPageHeader', 'firstPageFooter', 'evenPageHeader', 'evenPageFooter'].includes(field.story)
      || !['PAGE', 'NUMPAGES', 'DATE', 'TIME'].includes(field.field)
      || (field.offset !== undefined && !isDocumentTextBoundary(next[field.story], field.offset))
      || (field.instruction !== undefined && (typeof field.instruction !== 'string' || field.instruction.trim().split(/\s+/)[0]?.toUpperCase() !== field.field))
      || (field.cachedResult !== undefined && typeof field.cachedResult !== 'string')
      || (field.locked !== undefined && typeof field.locked !== 'boolean')
      || (field.containsNestedFields !== undefined && typeof field.containsNestedFields !== 'boolean')
      || (field.metadata !== undefined && (!field.metadata || typeof field.metadata !== 'object' || Array.isArray(field.metadata)))))) {
    throw new TypeError('Invalid section page fields')
  }
  next.pageFields = next.pageFields?.map(field => {
    if (field.textStyle !== undefined) documentDefaultStyle({ defaultStyle: { version: 1, text: field.textStyle, paragraph: documentStoryDefaultStyle(model).paragraph } })
    documentStoryFieldCache(field)
    return { ...field, ...(field.textStyle ? { textStyle: { ...field.textStyle } } : {}), ...(field.metadata ? { metadata: cloneModel(field.metadata) } : {}) }
  })
  for (const key of DOCUMENT_STORY_KEYS) {
    const content = next.storyContent?.[key]
    const previousContent = current.storyContent?.[key]
    if (content && previousContent?.locks && !Object.hasOwn(patch.storyContent ?? {}, key)) {
      const before = storyBuffer(current, key).value, after = storyBuffer(next, key).value
      const edit = documentStoryTextEdit(before, after)
      content.locks = editDocumentStoryLocks(previousContent.locks, before, edit.start, edit.end, edit.text.length)
    }
    if (content) validateDocumentStoryLocks(content.locks, storyBuffer(next, key).value)
  }
  const previous = sectionIndex > 0 ? resolveSectionHeaderFooter(model, sectionIds[sectionIndex - 1]!) : EMPTY_SECTION_HEADER_FOOTER
  for (const key of DOCUMENT_STORY_KEYS) {
    if (!links[key]) continue
    if (!sameSectionStory(current, next, key)) throw new Error(`Unlink the ${key} story before editing its content`)
    replaceSectionStory(next, previous, key)
  }
  for (const key of DOCUMENT_STORY_KEYS) assertDocumentStoryLocksPreserved(current, next, key, model)
  const stored = cloneModel(next)
  // A linked story has no local override. Each read follows the previous section.
  for (const key of DOCUMENT_STORY_KEYS) if (links[key]) replaceSectionStory(stored, EMPTY_SECTION_HEADER_FOOTER, key)
  const candidate = { ...work, sectionHeaderFooters: { ...work.sectionHeaderFooters, [sectionId]: stored } }
  reconcileDocumentEmbeddedEdits(model, candidate)
  validateDocumentContentControlRanges(candidate)
  Object.assign(model, candidate)
}

export function insertSectionPageField(
  model: DocumentModel,
  sectionId: string,
  story: DocumentPageField['story'],
  field: DocumentPageField['field'],
  details: Pick<DocumentPageField, 'offset' | 'cachedResult' | 'instruction'> = {},
): void {
  const current = resolveSectionHeaderFooter(model, sectionId)
  if (sectionStoryLinkedToPrevious(current, story)) throw new Error('Unlink the story before editing its fields')
  const { offset, cachedResult, instruction } = details
  applySectionHeaderFooter(model, sectionId, { pageFields: [...(current.pageFields ?? []), { story, field, offset, cachedResult, instruction }] })
}

export function renderSectionStory(section: DocumentSectionHeaderFooter, story: DocumentPageField['story'], page: number, total: number): string {
  const text = section[story]
  const fields = (section.pageFields ?? []).filter(field => field.story === story)
    .sort((a, b) => (a.offset ?? Infinity) - (b.offset ?? Infinity))
  let result = '', cursor = 0
  for (const field of fields) {
    const offset = Math.min(text.length, field.offset ?? text.length)
    result += text.slice(cursor, offset) + (field.offset === undefined ? ' ' : '')
    result += resolveDocumentPageFieldResult(field, page, total)
    cursor = offset
  }
  return result + text.slice(cursor)
}

export function resolveSectionHeaderFooter(model: DocumentModel, sectionId: string): DocumentSectionHeaderFooter {
  const sectionIds = documentSectionIds(model)
  const index = sectionIds.indexOf(sectionId)
  if (index < 0) return { ...EMPTY_SECTION_HEADER_FOOTER }
  let previous: DocumentSectionHeaderFooter = { ...EMPTY_SECTION_HEADER_FOOTER }
  for (let position = 0; position <= index; position++) {
    const stored = model.sectionHeaderFooters?.[sectionIds[position]!]
    const section: DocumentSectionHeaderFooter = stored ? { ...EMPTY_SECTION_HEADER_FOOTER, ...stored }
      : position === 0 ? { ...EMPTY_SECTION_HEADER_FOOTER } : { ...previous, linkToPrevious: true }
    if (!stored) delete section.storyLinkToPrevious
    const links = position === 0 ? sectionStoryLinks(EMPTY_SECTION_HEADER_FOOTER) : sectionStoryLinks(section)
    if (stored?.storyLinkToPrevious !== undefined) { validateSectionStoryLinkMap(stored.storyLinkToPrevious); section.storyLinkToPrevious = { ...links } }
    section.linkToPrevious = DOCUMENT_STORY_KEYS.every(story => links[story])
    for (const key of DOCUMENT_STORY_KEYS) if (links[key]) replaceSectionStory(section, previous, key)
    previous = projectDocumentSectionStories(section)
  }
  return cloneModel(previous)
}

export function sectionIdForBlock(model: DocumentModel, blockId: string): string {
  let sectionId = DEFAULT_DOCUMENT_SECTION_ID
  for (const block of sectionBodyBlocks(model.blocks)) {
    if (block.id === blockId) return block.type === DocBlockType.SectionBreak ? block.id : sectionId
    if (block.type === DocBlockType.SectionBreak) sectionId = block.id
  }
  return sectionId
}
