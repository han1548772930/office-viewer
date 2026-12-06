import type { DocumentModel } from '../domain/model'
import { cloneModel } from '../domain/serialization'
import { writeOfficeEmbedPublicResources } from '../features/embedding/office-embed-public'
import { documentDefaultStyle } from '../features/document/model/document-default-style'
import { documentUsesTraditionalPagination } from '../features/document/model/document-paragraph-pagination'
import { createRun } from '../features/document/model/document-model'
import { assertDocumentBodySerializable } from './document-body-codec'
import { bodyRecord, documentParagraphStyleToBody, documentRunStyleToBody } from './document-body-style'
import { documentBodyTopLevelSections, documentSectionSetupToBody } from './document-body-section'
import { documentPublicBodyIndex } from './document-public-body'
import { writePublicDocumentStories } from './document-output-stories'
import { writePublicDocumentNotes } from './document-output-notes'
import { assertOfficeDocumentSnapshotCommentAnchors } from './document-snapshot-source'
import type { UniverDocumentData } from './document-snapshot-types'
import { readDocumentPluginResources, refreshDocumentLatexPluginWrapper, writeDocumentPluginResources } from './document-plugin-resources'
import { documentEffectiveZoomRatio } from '../features/document/services/document-zoom'
import { normalizeDocumentWatermark } from '../features/document/watermark/document-watermark-model'
import { documentEffectiveSectionSetup, documentSectionSetup } from '../features/document/services/document-settings'
import { documentSectionIds } from '../features/document/services/section-header-footer'
import { documentShapeFieldsFromInput } from './document-shape-input'
import { writeDocumentShapePublicSnapshot } from './document-shape-public'

/** Detached v1.6.0 snapshot. It is built from the current command model, not
 * the unchanged input stream retained for Office/source preservation. */
export function documentToPublicSnapshot(model: DocumentModel, revision = 0): UniverDocumentData {
  const shapeFields = documentShapeFieldsFromInput(model)
  if (!model.id?.trim()) throw new TypeError('文档快照需要稳定单元身份。')
  if (!Number.isSafeInteger(revision) || revision < 0) throw new RangeError('文档快照版本必须为非负安全整数。')
  assertOfficeDocumentSnapshotCommentAnchors(model)
  const defaults = documentDefaultStyle(model), source = cloneModel(bodyRecord(bodyRecord(model.metadata?.univerDocumentSource).snapshot))
  const sourceRevision = source.rev === undefined ? 0 : source.rev
  if (typeof sourceRevision !== 'number' || !Number.isSafeInteger(sourceRevision) || sourceRevision < 0 || !Number.isSafeInteger(sourceRevision + revision)) {
    throw new RangeError('文档公开版本或累计编辑版本超出安全整数范围。')
  }
  const data = documentPublicBodyIndex(model).data, sections = documentBodyTopLevelSections(data.body)
  for (const [index, sectionId] of documentSectionIds(model).entries()) {
    const section = sections[index]
    if (!section) continue
    const setup = { ...documentSectionSetup(model, sectionId), pageNumberStart: documentEffectiveSectionSetup(model, sectionId).pageNumberStart }
    Object.assign(section, documentSectionSetupToBody(setup, section))
    if (setup.pageNumberStart === undefined) delete section.pageNumberStart
  }
  const originalStyle = bodyRecord(source.documentStyle ?? model.metadata?.documentStyle)
  const modern = model.metadata?.documentFlavor === 2
  const style = documentSectionSetupToBody(modern ? { ...model.sectionSetup, ...model.page,
    orientation: model.metadata?.documentPageOrientation === 'landscape' ? 'landscape' : 'portrait' } : { ...model.page, ...model.sectionSetup }, originalStyle)
  style.textStyle = documentRunStyleToBody(createRun('', { ...defaults.text, metadata: { univerTextStyle: bodyRecord(originalStyle.textStyle) } }))
  style.defaultParagraphStyle = documentParagraphStyleToBody(defaults.paragraph, originalStyle.defaultParagraphStyle)
  const flavor = model.metadata?.documentFlavor ?? originalStyle.documentFlavor ?? 1
  style.documentFlavor = flavor === 0 && documentUsesTraditionalPagination(model) ? 1 : flavor
  const stories = writePublicDocumentStories(model, source, sections), notes = writePublicDocumentNotes(model, source)
  const firstSection = sections[0] ?? {}
  for (const key of ['defaultHeaderId', 'defaultFooterId', 'firstPageHeaderId', 'firstPageFooterId', 'evenPageHeaderId', 'evenPageFooterId',
    'useFirstPageHeaderFooter', 'evenAndOddHeaders']) {
    if (firstSection[key] === undefined) delete style[key]
    else style[key] = firstSection[key]
  }
  const metadata = cloneModel(model.metadata ?? {})
  for (const key of ['univerDocumentSource', 'univerBodySource', 'univerBodyFirstSectionSource', 'documentEditingBlockHost',
    'documentEditingBlockSourceId', 'documentEditingBlockSourceHost', 'documentEditingContentGeometry', 'documentEditingSectionId', 'documentEditingSectionIds', 'documentEditingPublicSectionId']) delete metadata[key]
  const snapshot: UniverDocumentData = { ...source, ...data, id: model.id, title: model.name, rev: sourceRevision + revision, documentStyle: style,
    settings: { ...bodyRecord(source.settings), zoomRatio: documentEffectiveZoomRatio(model) },
    styles: model.metadata?.documentStyles ? cloneModel(bodyRecord(model.metadata.documentStyles)) as UniverDocumentData['styles'] : undefined,
    tableSource: data.tableSource, drawings: data.drawings, drawingsOrder: data.drawingsOrder, lists: data.lists,
    callouts: undefined, codes: undefined, latexFormulas: undefined,
    resources: writeDocumentPluginResources({ ...source, body: bodyRecord(model.metadata?.univerBodySource).body }, [data, ...Object.values(stories.headers), ...Object.values(stories.footers),
      ...Object.values(notes.notes), ...Object.values(notes.footnotes), ...Object.values(notes.endnotes)]),
    headers: Object.keys(stories.headers).length ? stories.headers : undefined, footers: Object.keys(stories.footers).length ? stories.footers : undefined,
    notes: Object.keys(notes.notes).length ? notes.notes : undefined,
    footnotes: Object.keys(notes.footnotes).length ? notes.footnotes : undefined, endnotes: Object.keys(notes.endnotes).length ? notes.endnotes : undefined,
    noteSettings: Object.keys(notes.noteSettings).length ? notes.noteSettings : undefined,
    customXmlParts: model.customXmlParts === undefined ? undefined : cloneModel(model.customXmlParts),
    officeStudio: { version: 1, metadata, ...shapeFields, ...(model.watermark === undefined ? {} : { watermark: normalizeDocumentWatermark(model.watermark) }),
      ...(model.nativeSignature === undefined ? {} : { nativeSignature: cloneModel(model.nativeSignature) }),
      ...(model.permissionRules === undefined ? {} : { permissionRules: cloneModel(model.permissionRules) }),
      ...(model.comments === undefined ? {} : { comments: cloneModel(model.comments) }) } }
  delete snapshot.text
  // Legacy input aliases and deleted modeled resources must not supersede
  // the current title/body when this public snapshot is reopened.
  delete snapshot.name
  const liveLatex = readDocumentPluginResources(snapshot.resources).latexFormulas ?? {}
  for (const entry of [snapshot, ...[snapshot.headers, snapshot.footers, snapshot.notes, snapshot.footnotes, snapshot.endnotes]
    .flatMap(group => Object.values(group ?? {}))]) {
    const value = bodyRecord(entry)
    delete value.latexFormulas
    if (value !== snapshot) refreshDocumentLatexPluginWrapper(value, liveLatex)
  }
  writeDocumentShapePublicSnapshot(model, snapshot)
  snapshot.resources = writeOfficeEmbedPublicResources(model, snapshot.resources)
  assertDocumentBodySerializable(snapshot)
  return snapshot
}
