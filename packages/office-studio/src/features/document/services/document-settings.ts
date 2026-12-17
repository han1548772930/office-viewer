import { DOCUMENT_NOTE_KINDS, DocBlockType, isDocumentNoteKind } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentModel, DocumentPageSetup, DocumentParagraphStyle, DocumentSectionSetup } from '../../../domain/model.ts'
import { DEFAULT_DOCUMENT_SECTION_ID, documentSectionIds } from './section-header-footer.ts'
import { validateDocumentNoteSettings } from '../notes/document-note-settings'
import { markDocumentParagraphPaginationAuthored } from '../model/document-paragraph-pagination'
import { cloneModel } from '../../../domain/serialization'
import { findDocumentBlock, tableForBlock } from '../model/document-model'
import { documentBlockChildContainers } from '../model/document-structural-blocks'
import { documentStoredBlockHosts } from '../model/document-block-host'
import { documentTableGrid } from '../model/document-table-grid'
import { documentTableColumnWidths } from '../model/document-table-style'
import { documentSectionColumns, validateDocumentSectionColumns, type DocumentSectionColumn } from '../model/document-section-columns'
import { DOCUMENT_PARAGRAPH_BORDER_FIELDS, documentParagraphBorderValue, type DocumentParagraphBorderField, type DocumentParagraphBorderValue } from '../model/document-horizontal-line'
import { DOCUMENT_LINE_SPACING_MINIMUM, DOCUMENT_PARAGRAPH_SPACING_FLAGS } from '../model/document-paragraph-spacing-constants'
import { documentExplicitParagraphSpacingPatch, markDocumentParagraphSpacingAuthored } from '../model/document-paragraph-spacing'

export type DocumentParagraphStylePatch = Partial<DocumentParagraphStyle> & Partial<Record<DocumentParagraphBorderField, DocumentParagraphBorderValue>>
export type DocumentSectionSetupPatch = Partial<DocumentSectionSetup>

export interface DocumentPageSetupRequest {
  pageSize: Pick<DocumentPageSetup, 'width' | 'height'>
  pageOrient: 0 | 1
  documentFlavor?: 0 | 1 | 2 | 3
  marginTop: number
  marginBottom: number
  marginLeft: number
  marginRight: number
}

export const DOCUMENT_MODERN_PAGE_MARGIN = 50 / 0.75

/** Imported documents may omit metadata; their page geometry remains authoritative. */
export function documentPageOrientation(model: Pick<DocumentModel, 'page' | 'metadata'>): 'portrait' | 'landscape' {
  const metadata = model.metadata ?? {}
  const orientation = metadata.documentPageOrientation
  if (orientation === 'portrait' || orientation === 'landscape') return orientation
  return model.page.width > model.page.height ? 'landscape' : 'portrait'
}

/** Validate public and editor DTOs before creating a candidate or touching input state. */
export function assertDocumentPageSetupRequest(value: unknown): asserts value is DocumentPageSetupRequest {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new TypeError('页面设置参数无效。')
  const size = Reflect.get(value, 'pageSize')
  if (!size || typeof size !== 'object' || Array.isArray(size)) throw new TypeError('页面尺寸参数无效。')
  if (![Reflect.get(size, 'width'), Reflect.get(size, 'height')].every(dimension => typeof dimension === 'number' && Number.isFinite(dimension) && dimension >= 1)
    || !['marginTop', 'marginBottom', 'marginLeft', 'marginRight'].every(key => {
      const margin = Reflect.get(value, key)
      return typeof margin === 'number' && Number.isFinite(margin) && margin >= 0
    })) throw new RangeError('页面尺寸须为正数，页边距须为非负数。')
  const orientation = Reflect.get(value, 'pageOrient'), flavor = Reflect.get(value, 'documentFlavor')
  if (orientation !== 0 && orientation !== 1) throw new RangeError('页面方向无效。')
  if (flavor !== undefined && (typeof flavor !== 'number' || ![0, 1, 2, 3].includes(flavor))) throw new RangeError('文档模式无效。')
}

export function prepareDocumentPageSetup(model: DocumentModel, request: DocumentPageSetupRequest): DocumentModel {
  assertDocumentPageSetupRequest(request)
  const page = { ...model.page, width: request.pageSize.width, height: request.pageSize.height, marginTop: request.marginTop, marginBottom: request.marginBottom,
    marginLeft: request.marginLeft, marginRight: request.marginRight }
  if (![page.width, page.height].every(value => Number.isFinite(value) && value >= 1)
    || ![page.marginTop, page.marginBottom, page.marginLeft, page.marginRight].every(value => Number.isFinite(value) && value >= 0)) {
    throw new RangeError('页面尺寸须为正数，页边距须为非负数。')
  }
  if (page.width <= page.marginLeft + page.marginRight || page.height <= page.marginTop + page.marginBottom) throw new RangeError('页边距必须保留可用内容区。')
  const candidate = cloneModel(model)
  candidate.page = page
  if (request.documentFlavor !== undefined) candidate.metadata = { ...candidate.metadata, documentFlavor: request.documentFlavor, documentFlavorContract: 'univer' }
  const modern = candidate.metadata?.documentFlavor === 2
  const orientation = request.pageOrient === 1 ? 'landscape' : 'portrait'
  candidate.metadata = { ...candidate.metadata, documentPageOrientation: orientation }
  if (!modern) {
    candidate.sectionSetup = { ...candidate.sectionSetup, ...page, orientation }
    for (const block of candidate.blocks) if (block.type === DocBlockType.SectionBreak) block.sectionBreak = {
      ...block.sectionBreak!, setup: { ...block.sectionBreak?.setup, ...page, orientation },
    }
  }
  for (const id of documentSectionIds(candidate)) documentEffectiveSectionSetup(candidate, id)
  const oldContentWidth = model.page.width - (model.metadata?.documentFlavor === 2 ? DOCUMENT_MODERN_PAGE_MARGIN * 2 : model.page.marginLeft + model.page.marginRight)
  const newContentWidth = page.width - (modern ? DOCUMENT_MODERN_PAGE_MARGIN * 2 : page.marginLeft + page.marginRight)
  if (Math.abs(oldContentWidth - newContentWidth) <= 2) return candidate
  const resizeTables = (blocks: DocumentBlock[]) => {
    for (const block of blocks) {
      const table = tableForBlock(block)
      if (table && (table.columnWidths?.length || table.style?.width !== undefined)) {
        const grid = documentTableGrid(table), widths = documentTableColumnWidths(table, grid.columnCount, oldContentWidth)
        const total = widths.reduce((sum, width) => sum + width, 0)
        if (Math.abs(total - oldContentWidth) <= 2) {
          table.columnWidths = widths.map(width => width / total * newContentWidth)
          table.style = { ...table.style, width: newContentWidth }
        }
      }
      for (const child of documentBlockChildContainers(block)) resizeTables(child)
    }
  }
  resizeTables(candidate.blocks)
  for (const entry of documentStoredBlockHosts(candidate)) resizeTables(entry.blocks)
  return candidate
}

export const DOCUMENT_PARAGRAPH_STYLE_FIELDS = [
  'align', 'indent', 'lineHeight', 'spaceBefore', 'spaceAfter', 'indentStart', 'indentEnd',
  'indentFirstLine', 'hanging', 'spacingRule', 'wordWrap', 'snapToGrid',
  'keepLines', 'keepNext', 'widowControl', 'pageBreakBefore',
  ...DOCUMENT_PARAGRAPH_SPACING_FLAGS,
] as const
export const DOCUMENT_PARAGRAPH_PATCH_FIELDS = [...DOCUMENT_PARAGRAPH_STYLE_FIELDS, 'direction', ...DOCUMENT_PARAGRAPH_BORDER_FIELDS] as const
const paragraphStyleFields = new Set<string>(DOCUMENT_PARAGRAPH_PATCH_FIELDS)

export function validateDocumentParagraphStylePatch(patch: DocumentParagraphStylePatch, currentSpacingRule: NonNullable<DocumentParagraphStyle['spacingRule']> = 'auto'): void {
  if (typeof patch !== 'object' || patch === null || Array.isArray(patch)) throw new TypeError('Paragraph style patch must be an object')
  for (const [key, value] of Object.entries(patch)) {
    if (!paragraphStyleFields.has(key)) throw new TypeError(`Unsupported paragraph setting: ${key}`)
    if (DOCUMENT_PARAGRAPH_BORDER_FIELDS.some(field => field === key)) { documentParagraphBorderValue(value); continue }
    if (key === 'direction') {
      if (value !== 'auto' && value !== 'ltr' && value !== 'rtl') throw new TypeError('Unsupported paragraph direction')
      continue
    }
    if (key === 'align') {
      if (typeof value !== 'string' || !['left', 'center', 'right', 'justify'].includes(value)) throw new TypeError('Unsupported paragraph alignment')
      continue
    }
    if (key === 'spacingRule') {
      if (typeof value !== 'string' || !['auto', 'atLeast', 'exact'].includes(value)) throw new TypeError('Unsupported line spacing rule')
      continue
    }
    if (['wordWrap', 'snapToGrid', 'keepLines', 'keepNext', 'widowControl', 'pageBreakBefore', ...DOCUMENT_PARAGRAPH_SPACING_FLAGS].includes(key)) {
      if (typeof value !== 'boolean') throw new TypeError(`Paragraph ${key} must be boolean`)
      continue
    }
    if (['indentStart', 'indentEnd', 'indentFirstLine'].includes(key)) {
      // Imported negative indents and Word's unbounded increment command are
      // author coordinates; the UI spinner range must not truncate them.
      if (typeof value !== 'number' || !Number.isFinite(value)) throw new RangeError(`Paragraph ${key} must be finite`)
      continue
    }
    if (typeof value !== 'number' || !Number.isFinite(value) || value < 0) throw new RangeError(`Paragraph ${key} must be a non-negative finite number`)
    if (key === 'lineHeight') {
      if (value === 0) throw new RangeError('Paragraph line height must be positive')
      const auto = (patch.spacingRule ?? currentSpacingRule) === 'auto'
      const minimum = auto ? .5 : DOCUMENT_LINE_SPACING_MINIMUM
      if (value < minimum || auto && value > 132) throw new RangeError(`Paragraph line spacing must be ${auto ? 'between 0.5 and 132' : 'at least ' + minimum}`)
    } else if (key === 'indent' && value > 100) throw new RangeError(`Paragraph ${key} must be between 0 and 100`)
  }
}

export function applyDocumentParagraphStylePatch(block: DocumentBlock, patch: DocumentParagraphStylePatch, preserveAutomaticSpacing = false): void {
  validateDocumentParagraphStylePatch(patch, block.style.spacingRule ?? 'auto')
  if (!['paragraph', 'heading', 'bullet', 'numbered', 'checklist', 'quote'].includes(block.type)) {
    throw new TypeError('Paragraph settings can only be applied to text paragraphs')
  }
  if (patch.spacingRule !== undefined && patch.lineHeight === undefined) {
    validateDocumentParagraphStylePatch({ lineHeight: block.style.lineHeight }, patch.spacingRule)
  }
  const local = preserveAutomaticSpacing ? { ...patch } : documentExplicitParagraphSpacingPatch(patch)
  for (const field of DOCUMENT_PARAGRAPH_BORDER_FIELDS) if (Object.hasOwn(local, field)) {
    const source = block.metadata.univerBodyParagraphSource
    const record = source && typeof source === 'object' && !Array.isArray(source) ? source as Record<string, unknown> : { version: 1 }
    const paragraph = record.paragraph && typeof record.paragraph === 'object' && !Array.isArray(record.paragraph)
      ? record.paragraph as Record<string, unknown> : { paragraphId: block.id }
    const style = paragraph.paragraphStyle && typeof paragraph.paragraphStyle === 'object' && !Array.isArray(paragraph.paragraphStyle)
      ? paragraph.paragraphStyle as Record<string, unknown> : {}
    paragraph.paragraphStyle = { ...style, [field]: cloneModel(local[field]) }
    block.metadata.univerBodyParagraphSource = { ...record, paragraph }
    delete local[field]
  }
  block.style = { ...block.style, ...local }
  markDocumentParagraphPaginationAuthored(block, local)
  markDocumentParagraphSpacingAuthored(block, local)
}

export function validateDocumentSectionSetupPatch(patch: DocumentSectionSetupPatch): void {
  if (!patch || typeof patch !== 'object' || Array.isArray(patch)) throw new TypeError('Section settings patch must be an object')
  const fields = new Set(['marginHeader', 'marginFooter', 'width', 'height', 'orientation', 'marginTop', 'marginRight', 'marginBottom', 'marginLeft', 'columnCount', 'columnGap', 'columnProperties', 'columnSource', 'columnSeparator', 'sectionStart', 'pageNumberStart', 'noteProperties', 'suppressEndnotes'])
  for (const key of Object.keys(patch)) if (!fields.has(key)) throw new TypeError(`Unsupported section setting: ${key}`)
  for (const value of [patch.marginHeader, patch.marginFooter]) {
    if (value !== undefined && (!Number.isFinite(value) || value < 0 || value > 200)) throw new RangeError('Header/footer distance must be between 0 and 200')
  }
  if (patch.orientation !== undefined && patch.orientation !== 'portrait' && patch.orientation !== 'landscape') throw new TypeError('Unsupported section orientation')
  if (patch.columnSeparator !== undefined && patch.columnSeparator !== 'none' && patch.columnSeparator !== 'line') throw new TypeError('Unsupported section column separator')
  if (patch.sectionStart !== undefined && !['unspecified', 'nextPage', 'continuous', 'nextColumn', 'evenPage', 'oddPage'].includes(patch.sectionStart)) throw new TypeError('Unsupported section start')
  for (const key of ['width', 'height', 'marginTop', 'marginRight', 'marginBottom', 'marginLeft', 'columnGap', 'pageNumberStart'] as const) {
    const value = patch[key]
    if (value !== undefined && (!Number.isFinite(value) || value < 0)) throw new RangeError(`Section ${key} must be a non-negative finite number`)
  }
  if (patch.width !== undefined && patch.width < 1) throw new RangeError('Section page width must be at least 1 pixel')
  if (patch.height !== undefined && patch.height < 1) throw new RangeError('Section page height must be at least 1 pixel')
  if (patch.pageNumberStart !== undefined && (!Number.isInteger(patch.pageNumberStart) || patch.pageNumberStart < 1)) throw new RangeError('Section page number start must be a positive integer')
  if (patch.columnCount !== undefined && (!Number.isInteger(patch.columnCount) || patch.columnCount < 1 || patch.columnCount > 45)) throw new RangeError('Section column count must be between 1 and 45')
  if (patch.columnProperties !== undefined) {
    validateDocumentSectionColumns(patch.columnProperties)
    if (patch.columnCount !== undefined && patch.columnCount !== patch.columnProperties.length) throw new RangeError('分节栏数与显式栏定义不一致。')
  }
  if (patch.columnSource !== undefined && (!patch.columnSource || typeof patch.columnSource !== 'object' || Array.isArray(patch.columnSource)
    || patch.columnSource.version !== 1 || typeof patch.columnSource.xml !== 'string' || patch.columnSource.xml.length > 1024 * 1024)) throw new TypeError('分节栏来源协议无效。')
  if (patch.columnGap !== undefined && patch.columnGap > 1e6) throw new RangeError('Section column gap cannot exceed the geometry budget')
  if (patch.suppressEndnotes !== undefined && typeof patch.suppressEndnotes !== 'boolean') throw new TypeError('Section endnote suppression must be boolean')
  if (patch.noteProperties !== undefined) {
    if (!patch.noteProperties || typeof patch.noteProperties !== 'object' || Array.isArray(patch.noteProperties)) throw new TypeError('Section note properties must be an object')
    for (const key of Object.keys(patch.noteProperties)) if (!isDocumentNoteKind(key)) throw new TypeError('Unsupported section note property: ' + key)
    for (const kind of DOCUMENT_NOTE_KINDS) if (patch.noteProperties[kind] !== undefined) validateDocumentNoteSettings(patch.noteProperties[kind]!, kind, 'section-validation')
  }
}

// The panel displays effective (including inherited) settings. Send only authored
// differences; projecting the whole form back would freeze unrelated page defaults.
export function documentSectionSettingsDelta(previous: DocumentSectionSetup, next: DocumentSectionSetup): DocumentSectionSetupPatch {
  const patch: DocumentSectionSetupPatch = Object.fromEntries(Object.entries(next).filter(([name, value]) =>
    value !== undefined && JSON.stringify(value) !== JSON.stringify(previous[name as keyof DocumentSectionSetup])))
  if (previous.columnProperties && !next.columnProperties) {
    // The model's explicit-to-equal command is a count with no columnProperties.
    patch.columnCount = next.columnCount ?? previous.columnProperties.length
  } else if (next.columnProperties && (patch.columnCount !== undefined || patch.columnGap !== undefined || patch.columnProperties)) {
    patch.columnProperties = cloneModel(next.columnProperties)
  }
  return patch
}

export function applyDocumentSectionSetupPatch(model: DocumentModel, sectionId: string, patch: DocumentSectionSetupPatch): void {
  validateDocumentSectionSetupPatch(patch)
  if (!documentSectionIds(model).includes(sectionId)) throw new RangeError(`Unknown document section: ${sectionId}`)
  const section = sectionId === DEFAULT_DOCUMENT_SECTION_ID
    ? undefined
    : findDocumentBlock(model, sectionId)
  if (sectionId !== DEFAULT_DOCUMENT_SECTION_ID && !section) throw new RangeError(`Unknown document section: ${sectionId}`)
  if (Object.values(patch).every(value => value === undefined)) return
  // Validate the effective geometry before publishing a mutation. The first
  // section's legacy page fields are also the defaults used by later sections.
  const prospectivePage = { ...model.page }
  const prospectiveSetup = { ...model.sectionSetup }
  const ownedPatch = cloneModel(patch)
  const equalIntent = ownedPatch.columnProperties === undefined && (ownedPatch.columnCount !== undefined || ownedPatch.columnGap !== undefined)
  if (ownedPatch.columnProperties) ownedPatch.columnCount = ownedPatch.columnProperties.length
  if (equalIntent) { delete prospectiveSetup.columnProperties }
  if (sectionId === DEFAULT_DOCUMENT_SECTION_ID) {
    for (const key of ['width', 'height', 'marginTop', 'marginRight', 'marginBottom', 'marginLeft'] as const) {
      if (patch[key] !== undefined) {
        prospectivePage[key] = patch[key]
        delete prospectiveSetup[key]
      }
    }
  }
  const firstSectionPatch = { ...ownedPatch }
  for (const key of ['width', 'height', 'marginTop', 'marginRight', 'marginBottom', 'marginLeft'] as const) delete firstSectionPatch[key]
  const prospective = {
    ...model,
    page: prospectivePage,
    sectionSetup: sectionId === DEFAULT_DOCUMENT_SECTION_ID ? { ...prospectiveSetup, ...firstSectionPatch } : model.sectionSetup,
    blocks: sectionId === DEFAULT_DOCUMENT_SECTION_ID ? model.blocks : cloneModel(model.blocks),
  }
  if (section) {
    const prospectiveSection = findDocumentBlock(prospective, sectionId)!
    prospectiveSection.sectionBreak = { ...section.sectionBreak!,
      setup: { ...section.sectionBreak?.setup, ...(equalIntent ? { columnProperties: undefined } : {}), ...ownedPatch } }
  }
  for (const id of sectionId === DEFAULT_DOCUMENT_SECTION_ID ? documentSectionIds(model) : [sectionId]) documentEffectiveSectionSetup(prospective, id)
  if (sectionId === DEFAULT_DOCUMENT_SECTION_ID) {
    const pagePatch: Partial<DocumentPageSetup> = {}
    for (const key of ['width', 'height', 'marginTop', 'marginRight', 'marginBottom', 'marginLeft'] as const) {
      if (patch[key] !== undefined) pagePatch[key] = patch[key]
    }
    model.page = { ...model.page, ...pagePatch }
    model.sectionSetup = { ...prospectiveSetup, ...firstSectionPatch }
    return
  }
  const block = section as DocumentBlock
  const { sectionStart, ...setupPatch } = ownedPatch
  block.sectionBreak = {
    ...block.sectionBreak!,
    ...(sectionStart === undefined ? {} : { type: sectionStart }),
    setup: { ...block.sectionBreak?.setup, ...(equalIntent ? { columnProperties: undefined } : {}), ...setupPatch },
  }
}

export function documentSectionSetup(model: DocumentModel, sectionId: string): DocumentSectionSetup {
  if (!documentSectionIds(model).includes(sectionId)) throw new RangeError(`Unknown document section: ${sectionId}`)
  if (sectionId === DEFAULT_DOCUMENT_SECTION_ID) {
    const setup: DocumentSectionSetup = { ...model.page, columnCount: 1, columnGap: 18, columnSeparator: 'none', pageNumberStart: 1, ...model.sectionSetup }
    if (setup.columnProperties) setup.columnCount = setup.columnProperties.length
    setup.orientation ??= (setup.width ?? model.page.width) > (setup.height ?? model.page.height) ? 'landscape' : 'portrait'
    return setup
  }
  const block = findDocumentBlock(model, sectionId)
  const setup: DocumentSectionSetup = { ...model.page, columnCount: 1, columnGap: 18, columnSeparator: 'none', sectionStart: block?.sectionBreak?.type, pageNumberStart: 1, ...block?.sectionBreak?.setup }
  if (setup.columnProperties) setup.columnCount = setup.columnProperties.length
  setup.orientation ??= (setup.width ?? model.page.width) > (setup.height ?? model.page.height) ? 'landscape' : 'portrait'
  return setup
}

export interface EffectiveDocumentSectionSetup {
  sectionId: string
  page: DocumentPageSetup
  orientation: 'portrait' | 'landscape'
  columnCount: number
  columnGap: number
  columnSeparator: 'none' | 'line'
  columns: DocumentSectionColumn[]
  /** Only an explicitly persisted value restarts a later section's numbering. */
  pageNumberStart?: number
  marginHeader: number
  marginFooter: number
}

/** Pure nominal geometry; missing section overrides use the legacy document defaults. */
export function documentEffectiveSectionSetup(model: DocumentModel, sectionId: string): EffectiveDocumentSectionSetup {
  const source = documentSectionSetup(model, sectionId)
  validateDocumentSectionSetupPatch(source)
  const nominalPage: DocumentPageSetup = {
    width: source.width ?? model.page.width, height: source.height ?? model.page.height,
    marginTop: source.marginTop ?? model.page.marginTop, marginBottom: source.marginBottom ?? model.page.marginBottom,
    marginLeft: source.marginLeft ?? model.page.marginLeft, marginRight: source.marginRight ?? model.page.marginRight,
  }
  const metadata = model.metadata ?? {}
  const modern = metadata.documentFlavor === 2
  const page = modern ? { ...model.page, marginTop: DOCUMENT_MODERN_PAGE_MARGIN, marginBottom: DOCUMENT_MODERN_PAGE_MARGIN,
    marginLeft: DOCUMENT_MODERN_PAGE_MARGIN, marginRight: DOCUMENT_MODERN_PAGE_MARGIN } : nominalPage
  const contentWidth = page.width - page.marginLeft - page.marginRight
  const contentHeight = page.height - page.marginTop - page.marginBottom
  if (![page.width, page.height, contentWidth, contentHeight].every(value => Number.isFinite(value) && value > 0)) {
    throw new RangeError('Section page size and margins must leave a positive finite content area')
  }
  const columns = documentSectionColumns(source, contentWidth), columnCount = columns.length, columnGap = source.columnGap ?? 18
  const explicit = sectionId === DEFAULT_DOCUMENT_SECTION_ID ? model.sectionSetup
    : findDocumentBlock(model, sectionId)?.sectionBreak?.setup
  return {
    sectionId, page, orientation: modern ? (metadata.documentPageOrientation === 'landscape' ? 'landscape' : 'portrait') : source.orientation ?? (page.width > page.height ? 'landscape' : 'portrait'),
    columnCount, columnGap, columns, columnSeparator: source.columnSeparator ?? 'none',
    ...(explicit?.pageNumberStart === undefined ? {} : { pageNumberStart: explicit.pageNumberStart }),
    marginHeader: source.marginHeader ?? 48, marginFooter: source.marginFooter ?? 48,
  }
}
