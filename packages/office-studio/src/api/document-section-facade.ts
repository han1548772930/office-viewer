import type { FDocument } from './facade'
import type { OfficeStudio } from './office-studio'
import { cloneModel } from '../domain/serialization'
import { bodyRecord, type UniverBodyRecord } from './document-body-style'
import { documentToPublicSnapshot } from './document-output'
import { assertDocumentSectionGridType, documentBodyTopLevelSections, documentSectionSetupToBody, type DocumentSectionGridType } from './document-body-section'
import { FDocumentObjectPermission } from './document-permission'
import { getDocumentSectionPermissionObjectId } from './document-permission-objects'
import { documentLocalSectionId } from '../features/document/model/document-public-section-id'
import { documentEffectiveSectionSetup } from '../features/document/services/document-settings'
import { resolveSectionHeaderFooter, sectionStoryLinkedToPrevious } from '../features/document/services/section-header-footer'
import { documentId } from '../features/document/model/document-model'
import { documentPublicFlavor } from '../features/document/model/document-public-flavor'
import { assertDocumentSnapshotViewPermission } from './document-snapshot-permissions'
import { assertTraditionalDocumentSections, DOCUMENT_SECTION_API_COMMAND, documentSectionStoryReference,
  type DocumentSectionApiRequest, type SectionHeaderFooterVariant } from './document-section-commands'

export { DocsSectionUnsupportedDocumentFlavorError } from './document-section-commands'
export interface DocumentSectionColumn { width: number; paddingEnd: number }
export interface DocumentSectionColumnOptions { gap?: number; widths?: number[]; separator?: boolean | number }
export interface FDocumentSectionPageSetup { pageNumberStart?: number; pageSize?: { width?: number; height?: number }; pageOrient?: number;
  marginTop?: number; marginBottom?: number; marginLeft?: number; marginRight?: number }
export interface DocumentInsertSectionBreakOptions extends UniverBodyRecord { nextSectionType?: number }
const PAGE_FIELDS = ['pageNumberStart', 'pageSize', 'pageOrient', 'marginTop', 'marginBottom', 'marginLeft', 'marginRight'] as const
const storyKey = (kind: 'header' | 'footer', variant: SectionHeaderFooterVariant) => variant === 'default' ? kind
  : variant === 'first' ? kind === 'header' ? 'firstPageHeader' : 'firstPageFooter' : kind === 'header' ? 'evenPageHeader' : 'evenPageFooter'

/** Stable section handles resolve their terminating public descriptor on every
 * call; the model continues to use its existing introducing break blocks. */
export class FDocumentSection {
  private readonly api: OfficeStudio
  private readonly document: FDocument
  private readonly sectionId: string
  constructor(api: OfficeStudio, document: FDocument, sectionId: string) {
    this.api = api
    this.document = document
    this.sectionId = sectionId
  }
  getId(): string { return this.sectionId }
  getPermission(): FDocumentObjectPermission { this.resolve(); return new FDocumentObjectPermission(this.api, this.document.id, getDocumentSectionPermissionObjectId('', this.sectionId)) }
  getIndex(): number { return this.resolve().index }
  getConfig(): UniverBodyRecord {
    const { config, localId } = this.resolve(), model = this.document.getModel()
    const block = localId === 'first' ? undefined : model.blocks.find(block => block.id === localId)
    const source = localId === 'first' ? bodyRecord(model.metadata?.univerBodyFirstSectionSource) : bodyRecord(block?.metadata.univerBodySectionSource)
    const setup = localId === 'first' ? model.sectionSetup : block?.sectionBreak?.setup
    const result = documentSectionSetupToBody(setup, source)
    result.sectionId = this.sectionId; result.startIndex = config.startIndex
    if (block?.sectionBreak?.type) result.sectionType = ['unspecified', 'continuous', 'nextColumn', 'nextPage', 'evenPage', 'oddPage'].indexOf(block.sectionBreak.type)
    for (const key of ['defaultHeaderId', 'defaultFooterId', 'firstPageHeaderId', 'firstPageFooterId', 'evenPageHeaderId', 'evenPageFooterId', 'useFirstPageHeaderFooter', 'evenAndOddHeaders']) {
      if (config[key] === undefined) delete result[key]; else result[key] = cloneModel(config[key])
    }
    const columnMode = bodyRecord(source.officeStudio).sectionColumnsMode
    if (columnMode === 'single' || columnMode === 'equal' && (setup?.columnCount ?? 1) === 1) result.columnProperties = []
    return result
  }
  getRange(): { startOffset: number; endOffset: number; segmentId: string } {
    const { index, config, sections } = this.resolve()
    return { startOffset: index === 0 ? 0 : Number(sections[index - 1]!.startIndex) + 1, endOffset: Number(config.startIndex), segmentId: '' }
  }
  getColumns(): DocumentSectionColumn[] { return cloneModel((this.getConfig().columnProperties ?? []) as DocumentSectionColumn[]) }
  describe() {
    const config = this.getConfig(), columns = this.getColumns(), headerFooter: Record<string, { segmentId: string | null; linkedToPrevious: boolean }> = {}
    for (const variant of ['default', 'first', 'even'] as const) for (const kind of ['header', 'footer'] as const) headerFooter[variant + (kind === 'header' ? 'Header' : 'Footer')] = {
      segmentId: this.getHeaderFooterId(kind, variant), linkedToPrevious: this.linked(kind, variant),
    }
    return { sectionId: this.sectionId, index: this.getIndex(), range: this.getRange(), columnCount: columns.length || 1, columns,
      columnSeparatorType: Number(config.columnSeparatorType ?? 0), sectionType: Number(config.sectionType ?? 0), headerFooter, config }
  }
  setColumns(columnCount: number, options: DocumentSectionColumnOptions = {}): boolean {
    if (!Number.isSafeInteger(columnCount) || columnCount < 1 || columnCount > 45 || options.gap !== undefined && (!Number.isFinite(options.gap) || options.gap < 0)
      || options.widths && options.widths.length !== columnCount) throw new RangeError('节栏数、栏宽或间距无效。')
    const width = this.getEffectivePageSetup().contentSize.width, gap = options.gap ?? 18
    const available = width - gap * (columnCount - 1)
    const widths = options.widths ?? Array.from({ length: columnCount }, () => available / columnCount)
    if (widths.some(value => !Number.isFinite(value) || value <= 0)) throw new RangeError('节栏宽必须为有限正数。')
    const separator = typeof options.separator === 'boolean' ? options.separator ? 2 : 1 : options.separator ?? 0
    return this.setColumnProperties(columnCount === 1 ? [] : widths.map((width, index) => ({ width, paddingEnd: index + 1 === columnCount ? 0 : gap })), separator)
  }
  setColumnProperties(columns: DocumentSectionColumn[], separator = 0): boolean {
    if (!Array.isArray(columns) || columns.length > 45 || ![0, 1, 2].includes(separator)
      || columns.some(column => !column || !Number.isFinite(column.width) || column.width <= 0 || !Number.isFinite(column.paddingEnd) || column.paddingEnd < 0)
      || columns.reduce((total, column) => total + column.width + column.paddingEnd, 0) > this.getEffectivePageSetup().contentSize.width) throw new RangeError('节栏宽或分隔线无效或超出可用宽度。')
    return this.update({ columnProperties: cloneModel(columns), columnSeparatorType: separator })
  }
  getGridType(): DocumentSectionGridType | undefined { return this.getConfig().gridType as DocumentSectionGridType | undefined }
  setGridType(gridType: DocumentSectionGridType): boolean { assertDocumentSectionGridType(gridType); return this.update({ gridType }) }
  getCharSpace(): number | undefined { return this.getConfig().charSpace as number | undefined }
  setCharSpace(charSpace: number): boolean { return this.update({ charSpace }) }
  getLinePitch(): number | undefined { return this.getConfig().linePitch as number | undefined }
  setLinePitch(linePitch: number): boolean { return this.update({ linePitch }) }
  setSectionType(sectionType: number): boolean {
    if (![0, 1, 2, 3, 4, 5].includes(sectionType)) throw new RangeError('节起始类型无效。')
    return this.update({ sectionType })
  }
  getPageSetup(): FDocumentSectionPageSetup {
    const config = this.getConfig()
    return Object.fromEntries(PAGE_FIELDS.filter(key => config[key] !== undefined).map(key => [key, cloneModel(config[key])]))
  }
  getEffectivePageSetup() {
    const { localId } = this.resolve(), effective = documentEffectiveSectionSetup(this.document.getModel(), localId), page = effective.page
    return { pageSize: { width: page.width, height: page.height }, pageOrient: effective.orientation === 'landscape' ? 1 : 0,
      margins: { top: page.marginTop, bottom: page.marginBottom, left: page.marginLeft, right: page.marginRight },
      contentSize: { width: page.width - page.marginLeft - page.marginRight, height: page.height - page.marginTop - page.marginBottom },
      ...(effective.pageNumberStart === undefined ? {} : { pageNumberStart: effective.pageNumberStart }) }
  }
  setPageSetup(setup: FDocumentSectionPageSetup): boolean {
    if (!setup || typeof setup !== 'object' || Object.keys(setup).some(key => !(PAGE_FIELDS as readonly string[]).includes(key))) throw new TypeError('节页面配置无效。')
    return this.update(setup as UniverBodyRecord)
  }
  ensureHeader(variant: SectionHeaderFooterVariant = 'default'): string { return this.ensure('header', variant) }
  ensureFooter(variant: SectionHeaderFooterVariant = 'default'): string { return this.ensure('footer', variant) }
  getHeaderId(variant: SectionHeaderFooterVariant = 'default'): string | null { return this.getHeaderFooterId('header', variant) }
  getFooterId(variant: SectionHeaderFooterVariant = 'default'): string | null { return this.getHeaderFooterId('footer', variant) }
  isHeaderLinkedToPrevious(variant: SectionHeaderFooterVariant = 'default'): boolean { return this.linked('header', variant) }
  isFooterLinkedToPrevious(variant: SectionHeaderFooterVariant = 'default'): boolean { return this.linked('footer', variant) }
  setHeaderLinkedToPrevious(linkedToPrevious: boolean, variant: SectionHeaderFooterVariant = 'default'): boolean { return this.setLinked('header', linkedToPrevious, variant) }
  setFooterLinkedToPrevious(linkedToPrevious: boolean, variant: SectionHeaderFooterVariant = 'default'): boolean { return this.setLinked('footer', linkedToPrevious, variant) }
  setHeaderFooterOptions(options: UniverBodyRecord): boolean {
    if (!options || Object.keys(options).some(key => !['defaultHeaderId', 'defaultFooterId', 'firstPageHeaderId', 'firstPageFooterId', 'evenPageHeaderId', 'evenPageFooterId',
      'useFirstPageHeaderFooter', 'evenAndOddHeaders', 'marginHeader', 'marginFooter'].includes(key))) throw new TypeError('节页眉页脚配置无效。')
    return this.update(options)
  }
  remove(): boolean { this.resolve(); return this.execute({ unitId: this.document.id, action: 'remove', sectionId: this.sectionId }) }
  update(patch: UniverBodyRecord): boolean { this.resolve(); return this.execute({ unitId: this.document.id, action: 'update', sectionId: this.sectionId, patch }) }
  private execute(input: DocumentSectionApiRequest): boolean { return this.api.executeCommandSync(DOCUMENT_SECTION_API_COMMAND, input) }
  private getHeaderFooterId(kind: 'header' | 'footer', variant: SectionHeaderFooterVariant): string | null {
    const value = this.resolve().config[documentSectionStoryReference(kind, variant)]
    return typeof value === 'string' ? value : null
  }
  private linked(kind: 'header' | 'footer', variant: SectionHeaderFooterVariant): boolean {
    const { index, localId } = this.resolve()
    return index > 0 && sectionStoryLinkedToPrevious(resolveSectionHeaderFooter(this.document.getModel(), localId), storyKey(kind, variant))
  }
  private setLinked(kind: 'header' | 'footer', linked: boolean, variant: SectionHeaderFooterVariant): boolean {
    this.resolve(); if (typeof linked !== 'boolean') throw new TypeError('页眉页脚链接状态必须为布尔值。')
    return this.execute({ unitId: this.document.id, action: 'header-footer', sectionId: this.sectionId, kind, variant, linked })
  }
  private ensure(kind: 'header' | 'footer', variant: SectionHeaderFooterVariant): string {
    const existing = this.getHeaderFooterId(kind, variant)
    if (existing) return existing
    const segmentId = documentId(kind)
    if (!this.execute({ unitId: this.document.id, action: 'header-footer', sectionId: this.sectionId, kind, variant, segmentId })) throw new Error('Failed to create section header/footer')
    return this.getHeaderFooterId(kind, variant) ?? segmentId
  }
  private resolve() {
    const model = this.document.getModel(); assertTraditionalDocumentSections(model)
    assertDocumentSnapshotViewPermission(model, this.api.currentUserId)
    const sections = documentBodyTopLevelSections(documentToPublicSnapshot(model).body!), index = sections.findIndex(section => section.sectionId === this.sectionId)
    const localId = documentLocalSectionId(model, this.sectionId)
    if (index < 0 || !localId) throw new Error(`Document section with id ${this.sectionId} not found.`)
    return { index, localId, config: cloneModel(sections[index]!), sections }
  }
}

export function getDocumentSections(api: OfficeStudio, document: FDocument): FDocumentSection[] {
  const model = document.getModel()
  assertDocumentSnapshotViewPermission(model, api.currentUserId)
  if (documentPublicFlavor(model) !== 1) return []
  return documentBodyTopLevelSections(documentToPublicSnapshot(model).body!).map(section => new FDocumentSection(api, document, String(section.sectionId)))
}
export function insertPublicDocumentSection(api: OfficeStudio, document: FDocument, offset: number, options: DocumentInsertSectionBreakOptions = {}): FDocumentSection | null {
  assertTraditionalDocumentSections(document.getModel())
  const { nextSectionType, ...config } = options, sectionId = documentId('section')
  return api.executeCommandSync(DOCUMENT_SECTION_API_COMMAND, { unitId: document.id, action: 'insert', offset, sectionId, config, nextSectionType })
    ? new FDocumentSection(api, document, sectionId) : null
}
export function insertPublicDocumentColumnBreak(api: OfficeStudio, document: FDocument, offset: number): boolean {
  assertTraditionalDocumentSections(document.getModel())
  return api.executeCommandSync(DOCUMENT_SECTION_API_COMMAND, { unitId: document.id, action: 'column-break', offset })
}
