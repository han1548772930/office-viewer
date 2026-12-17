import { DocBlockType } from '../domain/document-kinds'
import type { OfficeStudio } from './office-studio'
import type { DocumentModel } from '../domain/model'
import { cloneModel } from '../domain/serialization'
import { bodyRecord, type UniverBodyRecord } from './document-body-style'
import { assertDocumentBodySerializable } from './document-body-codec'
import { documentFromPublicInput } from './document-input'
import { documentToPublicSnapshot } from './document-output'
import { assertDocumentPermission, permissionTargetsForBlock, permissionTargetsForChangedBlocks } from '../features/document/permissions/document-permissions'
import { getDocumentSectionPermissionObjectId } from './document-permission-objects'
import { documentPublicBodyIndex, documentPublicRangeToFlat } from './document-public-body'
import { assertDocumentSectionGridType, documentBodyTopLevelSections, documentSectionSetupFromBody } from './document-body-section'
import { documentEffectiveSectionSetup } from '../features/document/services/document-settings'
import { documentId, textTargets } from '../features/document/model/document-model'
import { documentTextFieldParagraphs } from '../features/document/model/document-text-fields'
import { transformDocumentCommentAnchorsForBodyRangeEdit } from '../features/document/comments/document-comment-anchors'
import { assertDocumentTextSelectionEditable } from '../features/document/services/document-text-formatting'
import { reconcileDocumentContentControlBlockEdits } from '../features/document/model/content-control-block-edits'
import { documentSectionIds, resolveSectionHeaderFooter } from '../features/document/services/section-header-footer'
import { assertDocumentStoryLocksPreserved } from '../features/document/services/document-story-locks'
import { documentSectionSourceOwners } from '../features/document/model/document-section-source-owners'
import { documentPublicFlavor } from '../features/document/model/document-public-flavor'

export const DOCUMENT_SECTION_API_COMMAND = 'doc.command.section-api'
export type SectionHeaderFooterVariant = 'default' | 'first' | 'even'
export type DocumentSectionApiRequest = { unitId: string; allowUnspecified?: boolean } & (
  | { action: 'update'; sectionId: string; patch: UniverBodyRecord }
  | { action: 'insert'; offset: number; sectionId: string; config: UniverBodyRecord; nextSectionType?: number }
  | { action: 'remove'; sectionId: string }
  | { action: 'column-break'; offset: number }
  | { action: 'header-footer'; sectionId: string; kind: 'header' | 'footer'; variant: SectionHeaderFooterVariant; linked?: boolean; segmentId?: string }
)

const HEADER_FIELDS = ['defaultHeaderId', 'defaultFooterId', 'firstPageHeaderId', 'firstPageFooterId', 'evenPageHeaderId', 'evenPageFooterId', 'useFirstPageHeaderFooter', 'evenAndOddHeaders']
const SECTION_FIELDS = new Set(['pageNumberStart', 'pageSize', 'pageOrient', 'marginTop', 'marginBottom', 'marginLeft', 'marginRight',
  'marginHeader', 'marginFooter', 'columnProperties', 'columnSeparatorType', 'sectionType', 'gridType', 'charSpace', 'linePitch', ...HEADER_FIELDS, 'noteProperties', 'suppressEndnotes'])

export function assertTraditionalDocumentSections(model: DocumentModel): void {
  const flavor = documentPublicFlavor(model)
  if (flavor !== 1) throw new DocsSectionUnsupportedDocumentFlavorError()
}
export class DocsSectionUnsupportedDocumentFlavorError extends Error {
  constructor() { super('Section APIs are supported only in traditional documents. Use ColumnGroup APIs for modern documents.'); this.name = 'DocsSectionUnsupportedDocumentFlavorError' }
}

export function documentSectionStoryReference(kind: 'header' | 'footer', variant: SectionHeaderFooterVariant): string {
  if (!['header', 'footer'].includes(kind) || !['default', 'first', 'even'].includes(variant)) throw new TypeError('节页眉页脚类型无效。')
  return variant === 'default' ? kind === 'header' ? 'defaultHeaderId' : 'defaultFooterId'
    : `${variant}Page${kind === 'header' ? 'Header' : 'Footer'}Id`
}

function validateSectionPatch(patch: UniverBodyRecord): UniverBodyRecord {
  assertDocumentBodySerializable(patch)
  if (!patch || typeof patch !== 'object' || Array.isArray(patch) || Object.keys(patch).some(key => !SECTION_FIELDS.has(key))) throw new TypeError('公开节配置含不支持的字段。')
  if (patch.gridType !== undefined) assertDocumentSectionGridType(patch.gridType)
  if (patch.charSpace === null || patch.linePitch === null) throw new RangeError('节网格尺寸须为有限数值。')
  const defined = Object.fromEntries(Object.entries(cloneModel(patch)).filter(([, value]) => value != null))
  if (Array.isArray(defined.columnProperties) && defined.columnProperties.length === 0) delete defined.columnProperties
  documentSectionSetupFromBody(defined)
  for (const key of ['useFirstPageHeaderFooter', 'evenAndOddHeaders']) if (defined[key] !== undefined && defined[key] !== 0 && defined[key] !== 1) throw new TypeError('节页眉页脚选项必须为0/1。')
  for (const key of HEADER_FIELDS.filter(key => key.endsWith('Id'))) if (defined[key] !== undefined && (typeof defined[key] !== 'string' || !String(defined[key]).trim())) throw new TypeError('页眉页脚引用身份无效。')
  return defined
}

function topLevelOffset(model: DocumentModel, offset: number): void {
  const index = documentPublicBodyIndex(model)
  if (!Number.isSafeInteger(offset) || offset < 0 || offset > index.data.body.dataStream.length - 1) throw new RangeError('节插入位置无效。')
  if (index.structures.blocks.some(entry => (entry.block.type === DocBlockType.Table || entry.block.children || entry.block.columns)
    && offset > entry.start && offset < entry.end)) throw new RangeError('节和分栏符需要位于顶层正文。')
  const point = index.positions.find(position => offset >= position.start && offset <= position.end)
  if (point) {
    const target = textTargets(model).find(target => (target.cellBlockId ?? target.blockId) === point.block.id)
    if (target) {
      const local = documentPublicRangeToFlat(index, offset, offset), paragraphs = documentTextFieldParagraphs(model)
      const paragraph = paragraphs.find(paragraph => paragraph.block.id === point.block.id)!
      const at = local.startOffset - paragraph.absoluteStart
      assertDocumentTextSelectionEditable(model, { anchor: { ...target, offset: at }, focus: { ...target, offset: at } })
    }
  }
}

/** Only a section/column token changes length. Rebase all public coordinate
 * collections together; opaque provenance is retained and never used as text. */
function spliceBodyToken(body: UniverBodyRecord, at: number, insert: string): void {
  const stream = String(body.dataStream), removing = insert === '', delta = removing ? -1 : insert.length
  body.dataStream = stream.slice(0, at) + insert + stream.slice(at + (removing ? 1 : 0))
  const map = (value: number, end = false) => value > at || !removing && value === at ? value + delta : removing && value === at && end ? at : value
  for (const key of ['paragraphs', 'sectionBreaks', 'tables', 'customBlocks', 'docxRawCustomBlocks', 'customRanges', 'blockRanges', 'columnGroups', 'customDecorations', 'docxRawBlocks']) {
    const rows = body[key]
    if (!Array.isArray(rows)) continue
    body[key] = rows.flatMap(value => {
      const raw = { ...bodyRecord(value) }
      if (removing && key === 'sectionBreaks' && raw.startIndex === at) return []
      if (typeof raw.startIndex === 'number') raw.startIndex = map(raw.startIndex)
      if (typeof raw.endIndex === 'number') raw.endIndex = map(raw.endIndex, true)
      return [raw]
    })
  }
  if (Array.isArray(body.textRuns)) body.textRuns = body.textRuns.map(value => {
    const raw = bodyRecord(value)
    return { ...raw, st: map(Number(raw.st)), ed: map(Number(raw.ed), true) }
  }).filter(value => value.ed > value.st)
  if (Array.isArray(body.renderedPageBreaks)) body.renderedPageBreaks = body.renderedPageBreaks.map(value => typeof value === 'number' ? map(value) : value)
  const extension = bodyRecord(body.officeStudio)
  if (Array.isArray(extension.flowBreaks)) extension.flowBreaks = extension.flowBreaks.map(value => ({ ...bodyRecord(value), startIndex: map(Number(bodyRecord(value).startIndex)) }))
}

/** Native sources stay in original file order. Public descriptors follow their
 * terminating LF, while the first local section always has the key `first`.
 * A deleted descriptor and an unbound import need different export policies. */
function rebindSectionSources(source: DocumentModel, next: DocumentModel, previous: readonly UniverBodyRecord[], current: readonly UniverBodyRecord[]) {
  const owners = documentSectionSourceOwners(source)
  if (owners.version !== 1 || !Array.isArray(owners.ids)) return
  const before = documentSectionIds(source), after = documentSectionIds(next)
  if (previous.length !== before.length || current.length !== after.length) throw new RangeError('节来源与实际正文节数不一致。')
  const byPublic = new Map(current.map((section, index) => [section.sectionId, after[index]!] as const))
  const ancestry = new Map(previous.map((section, index) => [before[index]!, section.sectionId] as const))
  if (byPublic.size !== current.length || new Set(ancestry.values()).size !== previous.length) throw new RangeError('公开节身份重复。')
  const removed: number[] = []
  const prior = new Set(Array.isArray(owners.removed) ? owners.removed : [])
  const ids = owners.ids.map((id, index) => {
    if (id === null) {
      if (prior.has(index)) removed.push(index)
      return null
    }
    if (typeof id !== 'string' || !id.trim()) throw new RangeError('原生节来源身份无效。')
    const local = ancestry.has(id) ? byPublic.get(ancestry.get(id)) : undefined
    if (local === undefined) removed.push(index)
    return local ?? null
  })
  next.metadata ??= {}
  next.metadata.officeSectionLayoutOwners = { version: 1, ids, ...(removed.length ? { removed } : {}) }
}

export function captureDocumentSectionApiTarget(api: OfficeStudio, input: unknown): { unitId: string; assertCurrent(): void } {
  assertDocumentBodySerializable(input)
  const value = bodyRecord(input)
  if (typeof value.unitId !== 'string') throw new TypeError('节命令需要 unitId。')
  const unitId = value.unitId, model = api.getDocumentModel(unitId), revision = api.getDocumentRevision(unitId)
  const history = api.editor.history.captureSavepoint(unitId).generation, user = api.currentUserId, signature = JSON.stringify(input)
  return { unitId, assertCurrent: () => {
    if (api.getDocumentModel(unitId) !== model || api.getDocumentRevision(unitId) !== revision || api.currentUserId !== user
      || api.editor.history.captureSavepoint(unitId).generation !== history || JSON.stringify(input) !== signature) throw new RangeError('节命令的对象、参数、用户或历史已改变。')
  } }
}

export function registerDocumentSectionApiCommand(api: OfficeStudio): void {
  api.registerCommand<DocumentSectionApiRequest, boolean>(DOCUMENT_SECTION_API_COMMAND, input => {
    assertDocumentBodySerializable(input)
    const source = api.getDocumentModel(input.unitId)
    if (!source) return false
    const flavor = documentPublicFlavor(source)
    if (!(input.allowUnspecified === true && flavor === 0 && (input.action === 'header-footer' || input.action === 'update'))) assertTraditionalDocumentSections(source)
    const snapshot = documentToPublicSnapshot(source), body = bodyRecord(snapshot.body)
    const previous = documentBodyTopLevelSections(body)
    let sections = previous
    const at = 'sectionId' in input ? sections.findIndex(section => section.sectionId === input.sectionId) : -1
    const context = { documentId: input.unitId, userId: api.currentUserId, permissionAdminUserId: api.permissionAdminUserId }
    const targets = at < 0 ? [] : [{ scope: 'section' as const, id: getDocumentSectionPermissionObjectId('', String(sections[at]!.sectionId)) }]
    if (at >= 0) assertDocumentPermission(source.permissionRules ?? [], context, 'edit', targets)
    let textEdit: { start: number; end: number; text: string } | undefined
    if (input.action === 'update') {
      if (at < 0) return false
      const patch = validateSectionPatch(input.patch), next = { ...sections[at], ...patch }
      if (Array.isArray(input.patch.columnProperties) && input.patch.columnProperties.length === 0) {
        const localId = documentSectionIds(source)[at]!, effective = documentEffectiveSectionSetup(source, localId)
        next.columnProperties = [{ width: effective.page.width - effective.page.marginLeft - effective.page.marginRight, paddingEnd: 0 }]
        next.officeStudio = { ...bodyRecord(next.officeStudio), sectionColumnsMode: 'single' }
      } else if (input.patch.columnProperties !== undefined) next.officeStudio = { ...bodyRecord(next.officeStudio), sectionColumnsMode: 'explicit' }
      Object.assign(sections[at]!, next)
    } else if (input.action === 'insert' || input.action === 'column-break') {
      topLevelOffset(source, input.offset)
      const index = documentPublicBodyIndex(source), owner = index.structures.blocks.find(entry => input.offset >= entry.start && input.offset <= entry.end)
      if (owner) assertDocumentPermission(source.permissionRules ?? [], context, 'edit', permissionTargetsForBlock(source, owner.block.id))
      const flat = documentPublicRangeToFlat(index, input.offset, input.offset)
      textEdit = { start: flat.startOffset, end: flat.startOffset, text: '\n' }
      if (input.action === 'insert') {
        if (sections.some(section => section.sectionId === input.sectionId)) throw new RangeError('插入节身份已存在。')
        const config = validateSectionPatch(input.config), following = sections.find(section => Number(section.startIndex) >= input.offset)
        if (input.nextSectionType !== undefined) {
          validateSectionPatch({ sectionType: input.nextSectionType })
          if (!following) return false
          following.sectionType = input.nextSectionType
        }
        spliceBodyToken(body, input.offset, '\n')
        ;(body.sectionBreaks as UniverBodyRecord[]).push({ ...config, sectionId: input.sectionId, startIndex: input.offset })
        ;(body.sectionBreaks as UniverBodyRecord[]).sort((a, b) => Number(a.startIndex) - Number(b.startIndex))
        sections = documentBodyTopLevelSections(body)
      } else {
        spliceBodyToken(body, input.offset, '\v')
        const extension = bodyRecord(body.officeStudio)
        extension.flowBreaks = [...(Array.isArray(extension.flowBreaks) ? extension.flowBreaks : []),
          { startIndex: input.offset, blockId: documentId('column-break'), blockType: 'columnBreak', officeStudio: { version: 1, blockType: 'columnBreak' } }]
        body.officeStudio = extension
      }
    } else if (input.action === 'remove') {
      if (at < 0 || at === sections.length - 1) return false
      const index = documentPublicBodyIndex(source), offset = Number(sections[at]!.startIndex), flat = documentPublicRangeToFlat(index, offset, offset)
      textEdit = { start: flat.startOffset, end: flat.startOffset + 1, text: '' }
      spliceBodyToken(body, offset, '')
      sections = documentBodyTopLevelSections(body)
    } else if (input.action === 'header-footer') {
      if (at < 0) return false
      const reference = documentSectionStoryReference(input.kind, input.variant), mapKey = input.kind === 'header' ? 'headers' : 'footers'
      const linked = input.linked === true
      if (linked && at === 0) return false
      if (linked) {
        const previous = sections[at - 1]![reference]
        if (previous === undefined) delete sections[at]![reference]; else sections[at]![reference] = previous
      } else {
        const existing = sections[at]![reference]
        if (input.linked === undefined && typeof existing === 'string') return true
        const id = input.segmentId ?? documentId(input.kind), resources = { ...snapshot[mapKey] }
        const sourcePart = typeof existing === 'string' ? resources[existing] : undefined
        resources[id] = sourcePart ? cloneModel(sourcePart) : { body: { dataStream: '\r\n', paragraphs: [{ startIndex: 0, paragraphId: documentId('paragraph') }] } }
        resources[id][input.kind === 'header' ? 'headerId' : 'footerId'] = id
        snapshot[mapKey] = resources
        sections[at]![reference] = id
      }
    } else throw new TypeError('未知节 API 操作。')
    // The first descriptor is authoritative for the document's header defaults.
    for (const key of HEADER_FIELDS) {
      if (sections[0]?.[key] === undefined) delete snapshot.documentStyle![key]
      else snapshot.documentStyle![key] = sections[0][key]
    }
    return api.commitDocument(input.unitId, '编辑文档节', draft => {
      const base = cloneModel(source), savedComments = source.comments === undefined ? undefined : cloneModel(source.comments)
      if (textEdit) {
        delete base.comments
        if (snapshot.officeStudio) delete snapshot.officeStudio.comments
      }
      const next = documentFromPublicInput(snapshot, base)
      if (input.action === 'insert' || input.action === 'remove') rebindSectionSources(source, next, previous, sections)
      for (const id of documentSectionIds(next)) documentEffectiveSectionSetup(next, id)
      if (textEdit) {
        next.comments = savedComments
        const beforeParagraphs = documentTextFieldParagraphs(source), afterParagraphs = documentTextFieldParagraphs(next)
        const delta = (afterParagraphs.at(-1)?.absoluteEnd ?? 0) - (beforeParagraphs.at(-1)?.absoluteEnd ?? 0)
        transformDocumentCommentAnchorsForBodyRangeEdit(next, beforeParagraphs, afterParagraphs,
          textEdit.start, textEdit.start + Math.max(0, -delta), '\n'.repeat(Math.max(0, delta)))
      }
      reconcileDocumentContentControlBlockEdits(source, next, { absorbAdjacentInsertions: false })
      for (const id of documentSectionIds(source)) if (documentSectionIds(next).includes(id)) for (const story of ['header', 'footer', 'firstPageHeader', 'firstPageFooter', 'evenPageHeader', 'evenPageFooter'] as const) {
        assertDocumentStoryLocksPreserved(resolveSectionHeaderFooter(source, id), resolveSectionHeaderFooter(next, id), story, source)
      }
      assertDocumentPermission(source.permissionRules ?? [], context, 'edit', permissionTargetsForChangedBlocks(source, next))
      Object.assign(draft, next)
    })
  })
}
