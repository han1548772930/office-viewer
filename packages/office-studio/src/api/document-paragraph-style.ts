import { DocBlockType } from '../domain/document-kinds'
import type { OfficeStudio } from './office-studio'
import { cloneModel } from '../domain/serialization'
import { assertDocumentBodySerializable } from './document-body-codec'
import { bodyBoolean, bodyLength, bodyRecord, documentParagraphStyleFromBody, documentParagraphStyleToBody } from './document-body-style'
import { documentPublicBodyIndex, documentPublicParagraphs } from './document-public-body'
import { validatePublicDocumentTextStyle, setPublicDocumentTextStyle, patchedPublicRun, type UniverDocumentTextStyle } from './document-text-style'
import { resolveDocumentSegmentHost } from './document-segments'
import { documentModelForBlockHost, applyDocumentBlockHostModel } from '../features/document/services/document-block-host'
import { documentDefaultStyle } from '../features/document/model/document-default-style'
import { applyNamedParagraphStyle, findDocumentBlock, runText, textTargets, type DocumentNamedParagraphStyle } from '../features/document/model/document-model'
import { executeDocumentCommand } from '../features/document/commands/document-commands'
import { DOCUMENT_PARAGRAPH_BORDER_FIELDS, documentParagraphBorderValue, type DocumentParagraphBorderValue } from '../features/document/model/document-horizontal-line'
import { markDocumentParagraphPaginationAuthored } from '../features/document/model/document-paragraph-pagination'
import { DOCUMENT_PARAGRAPH_SPACING_FLAGS, markDocumentParagraphSpacingAuthored } from '../features/document/model/document-paragraph-spacing'
import { assertDocumentPermission, permissionTargetsForChangedBlocks } from '../features/document/permissions/document-permissions'

export const DOCUMENT_PARAGRAPH_STYLE_COMMAND = 'doc.command.update-paragraph-style'
export interface UniverDocumentTabStop {
  offset: number; alignment: 0 | 1 | 2 | 3; leader?: 0 | 1 | 2 | 3 | 4 | 5 | 6; clear?: boolean
}
export interface UniverDocumentParagraphStyle extends Record<string, unknown> {
  borderTop?: DocumentParagraphBorderValue; borderLeft?: DocumentParagraphBorderValue; borderBottom?: DocumentParagraphBorderValue
  borderRight?: DocumentParagraphBorderValue; borderBetween?: DocumentParagraphBorderValue
  textStyle?: UniverDocumentTextStyle; paragraphMarkTextStyle?: UniverDocumentTextStyle; paragraphMarkStyleId?: string
  horizontalAlign?: number; direction?: number; spacingRule?: number; lineSpacing?: number
  defaultTabStop?: number; fixedTabStops?: 0 | 1; tabStops?: readonly UniverDocumentTabStop[]
  keepLines?: 0 | 1; keepNext?: 0 | 1; widowControl?: 0 | 1; pageBreakBefore?: 0 | 1
}
export interface DocumentParagraphStyleCommandParams {
  unitId: string; segmentId?: string; paragraphId: string; startOffset: number; endOffset: number; style: UniverDocumentParagraphStyle
}
const BOOLEAN_FIELDS = ['fixedTabStops', 'eastAsianLineBreak', 'hangingPunctuation', 'topLinePunct', 'snapToGrid', 'beforeAutoSpacing', 'afterAutoSpacing',
  'contextualSpacing', 'keepLines', 'keepNext', 'pageBreakBefore', 'wordWrap', 'widowControl', 'suppressHyphenation'] as const
const LENGTH_FIELDS = ['indentFirstLine', 'hanging', 'indentStart', 'indentEnd', 'spaceAbove', 'spaceBelow'] as const
const FIELDS = new Set(['headingId', 'namedStyleType', 'outlineLevel', 'defaultTabStop', 'fontAlign', 'horizontalAlign', 'lineSpacing',
  'direction', 'spacingRule', 'tabStops', 'shading', 'paragraphFrame', 'textStyle', 'paragraphMarkTextStyle', 'paragraphMarkStyleId',
  ...BOOLEAN_FIELDS, ...LENGTH_FIELDS, ...DOCUMENT_PARAGRAPH_BORDER_FIELDS])

/** Fixed IParagraphStyle fields stay in the existing public paragraph source. */
export function validatePublicDocumentParagraphStyle(input: UniverDocumentParagraphStyle): UniverDocumentParagraphStyle {
  assertDocumentBodySerializable(input)
  if (!input || typeof input !== 'object' || Array.isArray(input)) throw new TypeError('公开段落格式必须为对象。')
  const style = cloneModel(input)
  for (const key of Object.keys(style)) {
    if (!FIELDS.has(key)) throw new TypeError(`不支持的公开段落格式：${key}`)
    if (style[key] === undefined) delete style[key]
  }
  for (const field of DOCUMENT_PARAGRAPH_BORDER_FIELDS) if (style[field] !== undefined) documentParagraphBorderValue(style[field])
  for (const field of BOOLEAN_FIELDS) if (style[field] !== undefined && style[field] !== 0 && style[field] !== 1) throw new TypeError(`公开段落 ${field} 必须为 0/1。`)
  for (const field of LENGTH_FIELDS) if (style[field] !== undefined) bodyLength(style[field], 11)
  for (const [field, maximum] of [['horizontalAlign', 6], ['direction', 2], ['spacingRule', 2], ['namedStyleType', 8], ['outlineLevel', 9]] as const) {
    const value = style[field]
    if (value !== undefined && (typeof value !== 'number' || !Number.isInteger(value) || value < 0 || value > maximum)) throw new RangeError(`公开段落 ${field} 无效。`)
  }
  for (const field of ['lineSpacing', 'defaultTabStop'] as const) {
    const value = style[field]
    if (value !== undefined && (typeof value !== 'number' || !Number.isFinite(value) || value < 0 || field === 'lineSpacing' && value === 0)) throw new RangeError(`公开段落 ${field} 无效。`)
  }
  for (const field of ['headingId', 'paragraphMarkStyleId'] as const) if (style[field] !== undefined && typeof style[field] !== 'string') throw new TypeError(`公开段落 ${field} 无效。`)
  if (style.fontAlign !== undefined && !['auto', 'top', 'center', 'baseline', 'bottom'].includes(String(style.fontAlign))) throw new TypeError('公开段落字体对齐无效。')
  for (const field of ['textStyle', 'paragraphMarkTextStyle'] as const) if (style[field] !== undefined) style[field] = validatePublicDocumentTextStyle(style[field]!)
  if (style.tabStops !== undefined && (!Array.isArray(style.tabStops) || style.tabStops.some(stop => {
    const value = bodyRecord(stop)
    return !stop || typeof stop !== 'object' || Array.isArray(stop) || typeof value.offset !== 'number' || !Number.isFinite(value.offset)
      || ![0, 1, 2, 3].some(align => align === value.alignment) || value.leader !== undefined && ![0, 1, 2, 3, 4, 5, 6].some(leader => leader === value.leader)
      || value.clear !== undefined && typeof value.clear !== 'boolean'
  }))) throw new TypeError('公开段落制表位无效。')
  if (style.shading !== undefined && (!style.shading || typeof style.shading !== 'object' || Array.isArray(style.shading))) throw new TypeError('公开段落底纹无效。')
  if (style.paragraphFrame !== undefined && style.paragraphFrame !== 0 && style.paragraphFrame !== 1
    && (!style.paragraphFrame || typeof style.paragraphFrame !== 'object' || Array.isArray(style.paragraphFrame))) throw new TypeError('公开段落文本框无效。')
  return style
}

export function assertDocumentParagraphStyleCommandParams(input: unknown): asserts input is DocumentParagraphStyleCommandParams {
  assertDocumentBodySerializable(input)
  const value = bodyRecord(input)
  if (typeof value.unitId !== 'string' || !value.unitId.trim() || typeof value.paragraphId !== 'string' || !value.paragraphId.trim()
    || value.segmentId !== undefined && typeof value.segmentId !== 'string' || !Number.isSafeInteger(value.startOffset) || !Number.isSafeInteger(value.endOffset)
    || Number(value.startOffset) < 0 || Number(value.endOffset) < Number(value.startOffset)) throw new TypeError('公开段落命令参数无效。')
  validatePublicDocumentParagraphStyle(value.style as UniverDocumentParagraphStyle)
}

export function captureDocumentParagraphStyleCommandTarget(api: OfficeStudio, input: unknown): { unitId: string; assertCurrent(): void } {
  assertDocumentParagraphStyleCommandParams(input)
  const unitId = input.unitId, source = api.getDocumentModel(unitId), revision = source ? api.getDocumentRevision(unitId) : undefined
  const history = api.editor.history.units[unitId], generation = source ? api.editor.history.captureSavepoint(unitId).generation : undefined
  const userId = api.currentUserId, signature = JSON.stringify(input)
  return { unitId, assertCurrent: () => {
    assertDocumentParagraphStyleCommandParams(input)
    if (api.getDocumentModel(unitId) !== source || source && (api.getDocumentRevision(unitId) !== revision
      || api.editor.history.captureSavepoint(unitId).generation !== generation) || api.editor.history.units[unitId] !== history
      || api.currentUserId !== userId || JSON.stringify(input) !== signature) throw new RangeError('公开段落命令的来源、参数、用户或历史已改变。')
  } }
}

/** The command shares the existing detached candidate, content locks, ACL and document history. */
export function registerDocumentParagraphStyleCommand(api: OfficeStudio): void {
  api.registerCommand<DocumentParagraphStyleCommandParams, boolean>(DOCUMENT_PARAGRAPH_STYLE_COMMAND, input => {
    assertDocumentParagraphStyleCommandParams(input)
    const source = api.getDocumentModel(input.unitId)
    if (!source || !Object.keys(input.style).length) return false
    const host = resolveDocumentSegmentHost(source, input.segmentId ?? ''), index = documentPublicBodyIndex(source, host)
    const paragraph = documentPublicParagraphs(index).find(paragraph => paragraph.paragraphId === input.paragraphId)
    if (!paragraph || paragraph.startOffset !== input.startOffset || paragraph.endOffset !== input.endOffset) return false
    const patch = validatePublicDocumentParagraphStyle(input.style), context = { documentId: input.unitId, userId: api.currentUserId, permissionAdminUserId: api.permissionAdminUserId }
    return api.commitDocument(input.unitId, '设置段落格式', draft => {
      const scoped = host ? documentModelForBlockHost(draft, host, true) : draft
      const target = textTargets(scoped).find(target => (target.cellBlockId ?? target.blockId) === input.paragraphId)
      if (!target) throw new RangeError('公开段落格式目标已不存在。')
      const selection = { anchor: { ...target, offset: 0 }, focus: { ...target, offset: 0 } }
      executeDocumentCommand(scoped, selection, { id: 'doc.command.format-paragraph', patch: {} }, context)
      const block = findDocumentBlock(scoped, input.paragraphId)!
      const retained = bodyRecord(block.metadata.univerBodyParagraphSource), publicParagraph = bodyRecord(retained.paragraph)
      const explicit = { ...documentParagraphStyleToBody(block.style, publicParagraph.paragraphStyle, block.metadata.univerParagraphPaginationResolution), ...patch }
      if (patch.spaceAbove !== undefined && patch.beforeAutoSpacing === undefined) explicit.beforeAutoSpacing = 0
      if (patch.spaceBelow !== undefined && patch.afterAutoSpacing === undefined) explicit.afterAutoSpacing = 0
      const names: DocumentNamedParagraphStyle[] = ['normal', 'normal', 'title', 'subtitle', 'heading1', 'heading2', 'heading3', 'heading4', 'heading5']
      if (typeof patch.namedStyleType === 'number' && patch.namedStyleType > 0) applyNamedParagraphStyle(block, names[patch.namedStyleType]!)
      const defaults = documentDefaultStyle(scoped), fontSize = patch.textStyle?.fs ?? block.runs[0]?.fontSize ?? defaults.text.fontSize
      block.style = documentParagraphStyleFromBody(explicit, { ...defaults, text: { ...defaults.text, fontSize }, paragraph: block.style })
      block.metadata.univerBodyParagraphSource = { ...retained, version: 1, paragraph: { ...publicParagraph, paragraphId: block.id, paragraphStyle: explicit } }
      if (typeof patch.outlineLevel === 'number') {
        if (patch.outlineLevel < 9) { block.type = 'heading'; block.level = patch.outlineLevel + 1 }
        else if (block.type === DocBlockType.Heading) { block.type = 'paragraph'; block.level = 0 }
      }
      if (patch.paragraphMarkTextStyle !== undefined) block.metadata.univerBodyParagraphMarkTextStyle = cloneModel(patch.paragraphMarkTextStyle)
      markDocumentParagraphPaginationAuthored(block, Object.fromEntries(['keepLines', 'keepNext', 'widowControl', 'pageBreakBefore'].filter(key => patch[key] !== undefined)
        .map(key => [key, bodyBoolean(patch[key])])))
      markDocumentParagraphSpacingAuthored(block, Object.fromEntries(DOCUMENT_PARAGRAPH_SPACING_FLAGS
        .filter(key => patch[key] !== undefined || key === 'beforeAutoSpacing' && patch.spaceAbove !== undefined || key === 'afterAutoSpacing' && patch.spaceBelow !== undefined)
        .map(key => [key, bodyBoolean(explicit[key])])))
      if (patch.textStyle) {
        const currentIndex = documentPublicBodyIndex(scoped)
        const current = documentPublicParagraphs(currentIndex).find(paragraph => paragraph.paragraphId === block.id)!
        setPublicDocumentTextStyle(scoped, currentIndex, current.startOffset, current.endOffset, patch.textStyle)
        if (!runText(block.runs)) block.runs = block.runs.map(run => patchedPublicRun(run, patch.textStyle!, scoped))
      }
      if (host) applyDocumentBlockHostModel(draft, host, scoped)
      assertDocumentPermission(source.permissionRules ?? [], context, 'edit', permissionTargetsForChangedBlocks(source, draft))
    })
  })
}
