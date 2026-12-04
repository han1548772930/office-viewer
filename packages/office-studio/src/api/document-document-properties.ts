import type { FDocument } from './facade'
import type { OfficeStudio } from './office-studio'
import { bodyRecord } from './document-body-style'
import { documentToPublicSnapshot } from './document-output'
import { DOCUMENT_SECTION_API_COMMAND, documentSectionStoryReference, type SectionHeaderFooterVariant } from './document-section-commands'
import { documentId } from '../features/document/model/document-model'
import { documentPublicFlavor } from '../features/document/model/document-public-flavor'
import { assertDocumentSnapshotViewPermission } from './document-snapshot-permissions'
import { documentBodyTopLevelSections } from './document-body-section'

export interface DocumentHeaderFooterOptions { marginHeader?: number; marginFooter?: number; useFirstPageHeaderFooter?: 0 | 1; evenAndOddHeaders?: 0 | 1 }

export function getPublicDocumentFlavor(document: FDocument): number {
  const model = document.getModel(); document.getSegmentModel()
  return documentPublicFlavor(model)
}
export function getDocumentHeaderFooterOptions(document: FDocument): DocumentHeaderFooterOptions {
  assertDocumentSnapshotViewPermission(document.getModel(), document.getCurrentUserId())
  const style = documentToPublicSnapshot(document.getModel()).documentStyle
  return Object.fromEntries(['marginHeader', 'marginFooter', 'useFirstPageHeaderFooter', 'evenAndOddHeaders']
    .filter(key => style[key] !== undefined).map(key => [key, style[key]]))
}
export function setDocumentHeaderFooterOptions(api: OfficeStudio, document: FDocument, options: DocumentHeaderFooterOptions): boolean {
  if (getPublicDocumentFlavor(document) === 2) throw new Error('The document is a modern document, header/footer is not supported.')
  if (!options || typeof options !== 'object' || Object.keys(options).some(key => !['marginHeader', 'marginFooter', 'useFirstPageHeaderFooter', 'evenAndOddHeaders'].includes(key))) throw new TypeError('文档页眉页脚配置无效。')
  assertDocumentSnapshotViewPermission(document.getModel(), document.getCurrentUserId())
  const sectionId = documentBodyTopLevelSections(documentToPublicSnapshot(document.getModel()).body)[0]?.sectionId
  return api.executeCommandSync(DOCUMENT_SECTION_API_COMMAND, { unitId: document.id, action: 'update', sectionId, patch: options, allowUnspecified: true })
}
export function ensureDocumentPageHeaderFooter(api: OfficeStudio, document: FDocument, kind: 'header' | 'footer', pageIndex = 0): string {
  if (getPublicDocumentFlavor(document) === 2) throw new Error('The document is a modern document, header/footer is not supported.')
  if (!Number.isSafeInteger(pageIndex) || pageIndex < 0) throw new RangeError('页眉页脚页码必须为非负整数。')
  assertDocumentSnapshotViewPermission(document.getModel(), document.getCurrentUserId())
  const snapshot = documentToPublicSnapshot(document.getModel()), style = bodyRecord(snapshot.documentStyle)
  const variant: SectionHeaderFooterVariant = pageIndex === 0 && style.useFirstPageHeaderFooter === 1 ? 'first'
    : (pageIndex + 1) % 2 === 0 && style.evenAndOddHeaders === 1 ? 'even' : 'default'
  const key = documentSectionStoryReference(kind, variant), first = documentBodyTopLevelSections(snapshot.body)[0]!, existing = first[key]
  if (typeof existing === 'string') return existing
  const segmentId = documentId(kind)
  if (!api.executeCommandSync(DOCUMENT_SECTION_API_COMMAND, { unitId: document.id, action: 'header-footer', sectionId: first.sectionId,
    kind, variant, segmentId, allowUnspecified: true })) throw new Error(`Failed to create page ${kind}.`)
  const updated = documentBodyTopLevelSections(documentToPublicSnapshot(document.getModel()).body)[0]?.[key]
  return typeof updated === 'string' ? updated : segmentId
}
