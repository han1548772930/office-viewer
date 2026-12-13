import { createBlankDocument, type DocumentBlock, type DocumentCommentMessage, type DocumentDefaultStyle, type DocumentGlossaryEntry, type DocumentModel, type DocumentPageField, type DocumentSectionBreakType, type DocumentSectionHeaderFooter, type DocumentStoryContent, type DocumentStoryLock, type DocumentThreadComment, type InlineRun } from '../domain/model.ts'
import type { ParseEnvelope } from './contracts.ts'
import { applyImportedDocumentWatermark } from './documentWatermarks.ts'
import { applyImportedDocumentShapes } from './documentShapes.ts'
import { array, finite, positive, record, text } from './validation.ts'
import { normalizeDocumentHighlight } from '../features/document/model/document-highlight.ts'
import { normalizeDocumentCompatibility } from '../features/document/model/document-compatibility'
import { normalizeDocumentNativeParagraphStyle as normalizeParagraphStyle } from '../features/document/model/document-native-paragraph-style'
import { applyImportedDocumentRevisions } from './document-native-revisions'
import { normalizeDocumentMailMergeConnection } from '../features/document/model/document-mail-merge-connection'
import { renumberDocumentNotes } from '../features/document/notes/document-notes.ts'
import { documentNumberingIndex } from './documentNumbering.ts'
import { officeNumberingMarkerBaseline } from '../features/document/model/document-office-numbering-marker.ts'
import { runText, sliceRuns, tableForBlock } from '../features/document/model/document-model.ts'
import { DOCUMENT_STORY_KEYS, documentStoryDefaultStyle, documentStoryFieldCache, documentStoryTextStyle, isDocumentTextBoundary, validateDocumentStoryContent, validateDocumentStoryLocks } from '../features/document/model/document-story.ts'
import { captureNativeWatermarkStoryBaselines } from './document-story-source-baseline.ts'
import { storyBuffer } from '../features/document/services/story-editor.ts'
import { validateDocumentOfficeSource } from './documentOfficeSource.ts'
import { documentTextFieldRanges } from '../features/document/model/document-text-fields.ts'
import { hydrateDocumentTocsFromNativeFields } from '../features/document/toc/document-native-toc.ts'
import { normalizeDocumentTocStyleSource } from '../features/document/toc/document-toc-native-font'
import { normalizeDocumentTable, normalizedDocumentTableId } from './documentTables'
import { claimParsedDocumentStoryBlocks, normalizeParsedDocumentBlockGroup, parsedDocumentBlockOwnership } from './documentAuxiliaryContent'
import { projectDocumentStoryBlocks } from '../features/document/model/document-story-blocks'
import { normalizeDocumentCustomXmlParts } from '../domain/document-custom-xml'
import { normalizeNativeDocumentContentControls } from './documentContentControls'
import { restoreNativeDocumentEmbedAnchors } from './office-embedding-interop'
import { hydrateNativeDocumentOfficeEmbeds } from './office-native-embedding'
import { normalizeWorkbook } from './workbookNormalizer'
import { normalizeDocumentStructures } from './documentStructures'
import { assertHydratedDocumentBookmarks, nativeBookmarkRetainedSource, normalizeNativeDocumentBookmarks } from './documentBookmarks'
import { cloneModel } from '../domain/serialization'
import { normalizeDocumentDrawingCarrierSources } from '../features/document/shapes/document-drawing-carriers'
import { normalizeParsedDocumentSectionGeometry } from './documentSectionGeometry'
import { parsedDocumentTextProjection, projectHiddenFieldInstructions, projectParsedDocumentFieldRanges } from './documentTextProjection'
import { normalizeParsedDocumentNotes, parsedDocumentSectionNoteSetup, projectParsedDocumentNoteStories } from './documentNotes'
import { assertDocumentNoteReferenceBoundaryRank, documentNoteReferenceOffsets } from '../features/document/model/document-note-boundary'
import { setDocumentImageAtom } from '../features/document/images/document-image-atom'
import { normalizeDocumentImage } from '../features/document/images/document-image-model'
import { readLatexNativeSource, type LatexFormula } from '../features/document/latex/latex-types'

const optionalNumber = (value: unknown): number | undefined => typeof value === 'number' && Number.isFinite(value) ? value : undefined

function normalizeRun(value: unknown, id: string): InlineRun {
  const raw = record(value)
  const style = record(raw.style)
  const verticalAlign = normalizeVerticalAlign(style.verticalAlign ?? style.vertAlign ?? raw.verticalAlign)
  const highlight = normalizeDocumentHighlight(style.highlight, style.backgroundColor)
  const eastAsiaFontFamily = text(style.fontFamilyEastAsia) || text(style.resolvedFontFamilyEastAsia)
  const run: InlineRun = {
    id, text: text(raw.text), bold: style.bold === true, italic: style.italic === true,
    underline: style.underline === true, strike: style.strike === true,
    ...(verticalAlign ? { verticalAlign } : {}),
    ...(highlight ? { highlight } : {}),
    ...(eastAsiaFontFamily ? { eastAsiaFontFamily } : {}),
    color: text(style.color, '#1f2937'), fontFamily: text(style.fontFamilyAscii) || text(style.resolvedFontFamilyAscii) || text(style.fontFamily, 'Aptos'), fontSize: positive(style.fontSizePt, 11),
    metadata: { source: raw, link: raw.link, ...(highlight ? { highlight } : {}), noteReference: raw.noteReference, noteBodyMarker: raw.noteBodyMarker },
  }
  if (raw.documentShapeRef !== undefined) {
    const reference = record(raw.documentShapeRef)
    if (reference.version !== 1 || typeof reference.shapeId !== 'string' || !reference.shapeId.trim()
      || typeof reference.runId !== 'string' || !reference.runId.trim() || run.text !== '\uFFFC') throw new TypeError('原生文档形状引用无效。')
    run.id = reference.runId
    run.metadata = { ...run.metadata, shapeAtom: { version: 1, shapeId: reference.shapeId, runId: run.id } }
  }
  if (raw.documentImageRef !== undefined) {
    const reference = record(raw.documentImageRef)
    if (raw.documentShapeRef !== undefined || reference.version !== 1 || typeof reference.imageId !== 'string' || !reference.imageId.trim()
      || typeof reference.runId !== 'string' || !reference.runId.trim() || run.text !== '\uFFFC') throw new TypeError('原生文档图片引用无效。')
    run.id = reference.runId
    const rawImage = record(reference.image)
    const image = normalizeDocumentImage({ ...rawImage, src: text(rawImage.src), alt: text(rawImage.alt), width: finite(rawImage.width), height: finite(rawImage.height) })
    run.metadata = { ...run.metadata, ...record(reference.metadata), officeImportedImageId: reference.imageId }
    setDocumentImageAtom(run, reference.imageId, image)
  }
  if (raw.documentChartRef !== undefined) {
    const reference = record(raw.documentChartRef)
    if (raw.documentShapeRef !== undefined || raw.documentImageRef !== undefined || reference.version !== 1
      || typeof reference.chartId !== 'string' || !reference.chartId.trim() || typeof reference.runId !== 'string'
      || !reference.runId.trim() || run.text !== '\uFFFC') throw new TypeError('原生文档图表引用无效。')
    run.id = reference.runId
    run.metadata = { ...run.metadata, chartAtom: { version: 1, chartId: reference.chartId, runId: run.id } }
  }
  if (raw.documentMathRef !== undefined) {
    const reference = record(raw.documentMathRef), { latex, mode } = reference
    if (raw.documentShapeRef !== undefined || raw.documentImageRef !== undefined || raw.documentChartRef !== undefined
      || reference.version !== 1 || run.text !== '\uFFFC' || typeof latex !== 'string' || !latex.trim() || latex.length > 65_536
      || mode !== 'inline' && mode !== 'block') throw new TypeError('原生文档公式引用无效。')
    const native = readLatexNativeSource(reference.native, latex, mode)
    if (!native) throw new TypeError('原生文档公式来源无效。')
    run.fontFamily = 'Cambria Math'
    run.fontSize = positive(reference.fontSizePt, run.fontSize)
    run.metadata = { ...run.metadata, latexFormula: { version: 1, latex, mode, native } satisfies LatexFormula }
  }
  if (raw.sourceFormat !== undefined) {
    validateStorySourceFormat(raw.sourceFormat)
    const declaration = record(raw.sourceFormat).positionedTab
    if (declaration !== undefined) {
      const { alignment, relativeTo, leader } = record(declaration)
      if (run.text !== '\t' || alignment !== 1 && alignment !== 2 && alignment !== 3
        || relativeTo !== 'margin' && relativeTo !== 'indent'
        || typeof leader !== 'number' || ![1, 2, 3, 4, 6].includes(leader)) throw new TypeError('原生定位制表符格式无效。')
      run.metadata = { ...run.metadata, univerTextStyle: { positionedTab: { alignment, relativeTo, leader } } }
    }
    const { id: _id, text: _text, metadata: _metadata, ...baseline } = run
    run.metadata = { ...run.metadata, officeTextStyleBaseline: baseline }
  }
  return run
}
function normalizeVerticalAlign(value: unknown): InlineRun['verticalAlign'] {
  if (value === 'sup' || value === 'super' || value === 'superscript') return 'superscript'
  if (value === 'sub' || value === 'subscript') return 'subscript'
  return undefined
}

function normalizeDefaultStyle(value: unknown): DocumentDefaultStyle | undefined {
  const raw = record(value)
  if (raw.version !== 1) return undefined
  const source = record(raw.text)
  const fontFamily = text(source.fontFamilyAscii) || text(source.resolvedFontFamilyAscii) || text(source.fontFamily, 'Aptos')
  const eastAsiaFontFamily = text(source.fontFamilyEastAsia) || text(source.resolvedFontFamilyEastAsia) || fontFamily
  const verticalAlign = normalizeVerticalAlign(source.verticalAlign)
  const highlight = normalizeDocumentHighlight(source.highlight, source.backgroundColor)
  const paragraph = record(raw.paragraph)
  return {
    version: 1,
    text: {
      fontFamily, eastAsiaFontFamily, fontSize: positive(source.fontSizePt, 12), color: text(source.color, 'auto'),
      bold: source.bold === true, italic: source.italic === true, underline: source.underline === true, strike: source.strike === true,
      ...(verticalAlign ? { verticalAlign } : {}), ...(highlight ? { highlight } : {}),
    },
    // Empty Word/ODF paragraph defaults use compatibility single/zero spacing.
    // The Rust Word reader supplies its separate absent-default fallback.
    paragraph: normalizeParagraphStyle({
      ...paragraph,
      spacing: { beforePt: 0, afterPt: 0, lineMultiplier: 1, ...record(paragraph.spacing) },
      ...(typeof raw.wordWrap === 'boolean' ? { wordWrap: raw.wordWrap } : {}),
      ...(raw.direction === 'auto' || raw.direction === 'ltr' || raw.direction === 'rtl' ? { direction: raw.direction } : {}),
    }),
  }
}
function normalizeBlock(value: unknown, fallbackId: string, lists: ReturnType<typeof documentNumberingIndex>, listScope = ''): DocumentBlock {
  const raw = record(value)
  const details = record(raw.details)
  const sectionBreakData = record(details.sectionBreak)
  const sectionBreakType = sectionBreakData.type ?? record(raw.sectionBreak).type
  const sectionBreak = sectionBreakType === 'unspecified' || sectionBreakType === 'nextPage' || sectionBreakType === 'continuous' || sectionBreakType === 'nextColumn' || sectionBreakType === 'evenPage' || sectionBreakType === 'oddPage'
    ? { type: sectionBreakType as DocumentSectionBreakType }
    : undefined
  const pageBreak = details.pageBreak === true || raw.pageBreak === true || raw.type === 'page_break' || raw.type === 'pageBreak'
  const columnBreak = details.columnBreak === true || raw.columnBreak === true || raw.type === 'column_break' || raw.type === 'columnBreak'
  const style = record(details.style)
  const styleId = (text(details.styleId) || text(style.styleId)).toLowerCase()
  const titleStyle = styleId === 'title' || styleId === 'subtitle' ? styleId : undefined
  const id = raw.type === 'table' ? normalizedDocumentTableId(raw, fallbackId) : text(raw.id, fallbackId)
  const instructions = projectHiddenFieldInstructions(details)
  const nativeInlines = instructions.inlines
  const runs = nativeInlines.map((inline, index) => {
    const run = normalizeRun(inline, id+'-run-'+index)
    run.metadata = { ...run.metadata, officeParsedRunSource: { version: 1, index } }
    return run
  })
  if (!runs.length) runs.push(normalizeRun({ text: instructions.literal === undefined ? text(raw.content) : '', sourceFormat: details.paragraphMarkSourceFormat }, id+'-run-0'))
  const level = Math.min(6, Math.max(0, finite(details.headingLevel, finite(style.headingLevel))))
  const numbering = record(details.numbering)
  const listLevel = Math.min(8, Math.max(0, Math.trunc(finite(numbering.ilvl, finite(numbering.level)))))
  const definition = typeof numbering.numId === 'number' ? lists.get(numbering.numId) : undefined
  const format = definition?.levels.get(listLevel)?.format
  const listLabel = text(details.listLabel).trimStart()
  const checklistLabel = listLabel.startsWith('☐') || listLabel.startsWith('☑')
  const type = sectionBreak ? 'sectionBreak' : columnBreak ? 'columnBreak' : pageBreak ? 'pageBreak' : raw.type === 'table' ? 'table' : raw.type === 'figure' ? 'image'
    : titleStyle ? 'paragraph' : raw.type === 'heading' || raw.type === 'section_heading' || level > 0 ? 'heading'
      : checklistLabel ? 'checklist'
        : Object.keys(numbering).length && numbering.numId !== 0
          ? (format ? format !== 'bullet' : /^[\d一二三四五六七八九十]|^[a-z]+[.)]/i.test(listLabel)) ? 'numbered' : 'bullet'
          : 'paragraph'
  const block: DocumentBlock = {
    id, type, level, runs: ['sectionBreak', 'columnBreak', 'pageBreak'].includes(type) ? [] : runs,
    style: normalizeParagraphStyle(style),
    metadata: { source: raw, sourceRefs: raw.sourceRefs, style, listLabel: details.listLabel, numbering, ...(titleStyle ? { namedStyleType: titleStyle } : {}) },
  }
  if (details.officeParagraphBorders !== undefined) {
    const borders = record(details.officeParagraphBorders)
    if (borders.version !== 1 || !borders.borders || typeof borders.borders !== 'object' || Array.isArray(borders.borders)) {
      throw new TypeError('原生段落边框来源无效。')
    }
    block.metadata.documentParagraphBorderSource = cloneModel(borders)
  }
  if (details.officeParagraphSpacingSource !== undefined) {
    const source = record(details.officeParagraphSpacingSource), inherited = record(source.inherited)
    if (source.version !== 1 || ['spaceBeforePx', 'spaceAfterPx'].some(field => typeof inherited[field] !== 'number'
      || !Number.isFinite(inherited[field]) || (inherited[field] as number) < 0)
      || ['beforeAutoSpacing', 'afterAutoSpacing', 'contextualSpacing'].some(field => inherited[field] !== undefined && typeof inherited[field] !== 'boolean')
      || source.styleId !== undefined && (typeof source.styleId !== 'string' || !source.styleId)) {
      throw new TypeError('原生段落间距继承来源无效。')
    }
    block.metadata.officeParagraphSpacingSource = cloneModel(source)
  }
  if (block.runs.length === 1 && record(block.runs[0]?.metadata?.latexFormula).mode === 'block') {
    block.metadata.latexFormulaBlock = true
  }
  if (details.headingCollapsed !== undefined) {
    if (typeof details.headingCollapsed !== 'boolean') throw new TypeError('DOCX 标题折叠属性必须为布尔值。')
    block.metadata.headingCollapsed = details.headingCollapsed
  }
  const taggedFields = array(raw.children).map(child => ({ id: text(record(child).id), field: record(record(record(child).details).field) }))
  const codeBookmark = array(details.bookmarks).map((bookmark) => text(record(bookmark).name)).find((name) => name.startsWith('office_code_v1_'))
  const codeTag = codeBookmark?.replace(/^office_code_v1_/, 'office-code:v1:').replaceAll('_', ':')
    ?? taggedFields.map(({ field }) => text(field.tag)).find((tag) => tag.startsWith('office-code:v1:'))
  if (codeTag) {
    const [, , languageValue, lineNumberValue] = codeTag.split(':')
    const languages = ['plain', 'javascript', 'typescript', 'json', 'css', 'html', 'python', 'sql', 'rust']
    const language = languages.includes(languageValue ?? '') ? languageValue! : 'plain'
    const source = runText(block.runs)
    block.metadata.codeBlock = { source, language, lineNumbers: lineNumberValue === '1' }
    const plainRanges = array(details.bookmarks).map(bookmark => text(record(bookmark).name))
      .map(name => /^office_code_plain_v1_(\d+)_(\d+)$/.exec(name)).filter(match => match !== null)
      .map(match => ({ start: Number(match[1]), end: Number(match[2]) }))
    for (const range of plainRanges) if (!isDocumentTextBoundary(source, range.start) || !isDocumentTextBoundary(source, range.end) || range.start >= range.end) throw new RangeError('代码块清除格式的 DOCX 范围无效。')
    if (plainRanges.length) {
      const boundaries = [...new Set([0, source.length, ...plainRanges.flatMap(range => [range.start, range.end])])].sort((a, b) => a - b)
      block.runs = boundaries.slice(0, -1).flatMap((start, index) => {
        const end = boundaries[index + 1]!, plain = plainRanges.some(range => range.start <= start && end <= range.end)
        return sliceRuns(block.runs, start, end).map(run => plain ? { ...run, metadata: { ...run.metadata, codeSyntaxHighlight: false } } : run)
      })
    }
  } else {
    for (const [inlineIndex, inline] of nativeInlines.entries()) {
      if (record(inline).type !== 'form_field') continue
      const field = taggedFields.find(candidate => candidate.id === text(record(inline).blockId)
        && text(candidate.field.tag).startsWith('office-latex:v1:'))?.field
      if (!field) continue
      const source = text(record(inline).text)
      const mode = text(field.tag).endsWith(':block') ? 'block' : 'inline'
      const run = block.runs[inlineIndex]
      if (run) {
        run.text = '\uFFFC'
        run.fontFamily = 'Cambria Math'
        run.metadata = { ...run.metadata, latexFormula: { latex: source, mode, version: 1 } }
        if (mode === 'block') {
          block.metadata.latexFormulaBlock = true
          block.style = { ...block.style, align: 'center', spaceBefore: 8, spaceAfter: 8 }
        }
      }
    }
  }
  const numberingId = numbering.numId
  const numberingListId = listScope + text(details.numberingListId, `num-${numberingId}`)
  const hasNumbering = Object.keys(numbering).length > 0 && numberingId !== 0 && ['paragraph', 'heading', 'numbered', 'bullet', 'checklist'].includes(type)
  if (type === 'numbered' || type === 'bullet' || type === 'checklist') block.level = listLevel
  else if (hasNumbering) block.metadata.numberingLevel = listLevel
  if (hasNumbering && type !== 'checklist' && definition?.preset && definition.levels.has(listLevel)) {
    block.list = { id: numberingListId, preset: definition.preset }
  }
  if (definition && hasNumbering) {
    block.metadata.numberingDefinition = definition.definition
    block.metadata.numberingListId = numberingListId
  }
  if (type === 'checklist') block.checklist = {
    listId: typeof numberingId === 'string' || typeof numberingId === 'number' ? listScope + String(numberingId) : id,
    checked: listLabel.startsWith('☑'),
  }
  const officeNumberingMarker = record(details.officeNumberingMarker)
  if (officeNumberingMarker.version === 1 && typeof officeNumberingMarker.xml === 'string' && typeof officeNumberingMarker.text === 'string' && typeof officeNumberingMarker.bookmark === 'string' && typeof officeNumberingMarker.bookmarkId === 'number' && Number.isSafeInteger(officeNumberingMarker.bookmarkId)) {
    block.metadata.officeNumberingMarker = { ...officeNumberingMarker, baseline: officeNumberingMarkerBaseline(block, officeNumberingMarker.text) }
  }
  if (sectionBreak) block.sectionBreak = sectionBreak
  if (type === 'image') {
    const image = record(details.image)
    const src = text(details.src, text(details.asset, text(image.src)))
    // Duke's current figure DTO names pixel dimensions width/height. Older
    // normalized envelopes may already use the explicit widthPx/heightPx keys.
    const width = positive(details.widthPx, positive(details.width, positive(image.widthPx, positive(image.width, 320))))
    const height = positive(details.heightPx, positive(details.height, positive(image.heightPx, positive(image.height, 180))))
    block.metadata.image = {
      src, width, height,
      alt: text(details.alt, text(details.description, text(raw.content))),
    }
    block.metadata.src = src
    block.metadata.width = width
    block.metadata.height = height
  }
  if (type === 'table') {
    block.metadata.table = normalizeDocumentTable(raw, id, (child, childId) => normalizeBlock(child, childId, lists))
    const officeTable = record(details.officeTable)
    if (officeTable.topologyMatches === false) block.metadata.officeTableStaleSource = { ...officeTable }
    block.runs = []
  }
  if (details.documentTextFields !== undefined) {
    block.metadata.documentTextFields = details.documentTextFields
  }
  if (details.nativeFieldSource !== undefined) block.metadata.nativeFieldSource = details.nativeFieldSource
  if (details.nativeComplexInlineBreak === true) block.metadata.nativeComplexInlineBreak = true
  if (details.sourceFormat !== undefined) {
    validateStorySourceFormat(details.sourceFormat)
    block.metadata.officeParagraphStyleBaseline = { ...block.style }
    block.metadata.officeParagraphSemanticBaseline = { type: block.type, level: block.level, namedStyleType: block.metadata.namedStyleType }
  }
  return block
}

/** The native reader names each break after the section's starting body
 * node. Unattached sections must leave a hole instead of shifting all later
 * headers, columns, notes and grids onto the previous owner's block. */
function parsedSectionMarkers(data: Record<string, unknown>, blocks: DocumentBlock[], legacy?: DocumentModel) {
  const layout = array(data.sectionLayout), documentId = text(data.documentId)
  const markers = blocks.filter(block => block.type === 'sectionBreak')
  const bySource = new Map<string, DocumentBlock | undefined>(), byId = new Map<string, DocumentBlock | undefined>()
  for (const marker of markers) {
    const sourceId = text(record(marker.metadata.source).id) || marker.id
    bySource.set(sourceId, bySource.has(sourceId) ? undefined : marker)
    byId.set(marker.id, byId.has(marker.id) ? undefined : marker)
  }
  const owners = legacy?.metadata?.officeSectionLayoutOwners
  const saved = record(owners), ids = array(saved.ids)
  const declared = layout.slice(1).map(value => {
    const node = record(value).startNodeIndex
    return documentId && typeof node === 'number' && Number.isSafeInteger(node) && node > 0
      ? `${documentId}-section-break-${node}` : undefined
  })
  const nativePrefix = `${documentId}-section-break-`
  const native = !!documentId && [...bySource.keys()].some(id => id.startsWith(nativePrefix)
    && /^\d+$/.test(id.slice(nativePrefix.length)))
  const original = legacy && owners === undefined ? array(data.blocks).map(record).filter(block => {
    const story = text(record(array(block.sourceRefs)[0]).story, 'body')
    return story === 'body' && !!(record(record(block.details).sectionBreak).type ?? record(block.sectionBreak).type)
  }) : []
  const used = new Set<string>(), duplicates = new Set<string>()
  const resolved = declared.map((id, index) => {
    let marker: DocumentBlock | undefined
    if (owners !== undefined) {
      if (saved.version !== 1 || ids.length !== layout.length || ids[0] !== 'first') return undefined
      marker = byId.get(text(ids[index + 1]))
    } else if (native) marker = id ? bySource.get(id) : undefined
    else if (legacy) {
      if (original.length === declared.length) marker = bySource.get(text(original[index]?.id))
    } else if (markers.length === declared.length) marker = markers[index]
    if (!marker || marker.id === 'first') return undefined
    if (used.has(marker.id)) duplicates.add(marker.id)
    used.add(marker.id)
    return marker
  })
  return resolved.map(marker => marker && !duplicates.has(marker.id) ? marker : undefined)
}

function normalizeSectionHeaderFooters(data: Record<string, unknown>, sectionBreaks: readonly (DocumentBlock | undefined)[], model: DocumentModel, lists: ReturnType<typeof documentNumberingIndex>, claimed: Set<string>): Record<string, DocumentSectionHeaderFooter> {
  const layout = array(data.sectionLayout)
  if (!layout.length) return {}
  const parsedBlocks = array(data.blocks).map(record)
  const result: Record<string, DocumentSectionHeaderFooter> = {}
  const sourceStory = (partName: string, kind: 'header' | 'footer') => parsedBlocks.find(block => block.type === kind
    && (array(block.sourceRefs).some(source => text(record(source).partName) === partName)
      || text(block.id).endsWith(`/${partName}/story`)))
  for (const [index, rawSection] of layout.entries()) {
    const section = record(rawSection)
    const sectionId = index === 0 ? 'first' : sectionBreaks[index - 1]?.id
    if (!sectionId) continue
    const headerFields: Record<string, 'header' | 'firstPageHeader' | 'evenPageHeader'> = {
      default: 'header', first: 'firstPageHeader', even: 'evenPageHeader',
    }
    const footerFields: Record<string, 'footer' | 'firstPageFooter' | 'evenPageFooter'> = {
      default: 'footer', first: 'firstPageFooter', even: 'evenPageFooter',
    }
    const value: DocumentSectionHeaderFooter = {
      header: '', footer: '', firstPageHeader: '', firstPageFooter: '', evenPageHeader: '', evenPageFooter: '',
      pageFields: [],
      differentFirstPage: typeof section.differentFirstPage === 'boolean' ? section.differentFirstPage
        : text(section.sectionPropertiesXml).includes('titlePg'),
      differentOddEven: data.evenAndOddHeaders === true,
      linkToPrevious: index > 0 && !array(section.headerSections).length && !array(section.footerSections).length,
    }
    const defined = new Set<DocumentPageField['story']>()
    for (const entry of array(section.headerSections)) {
      const reference = record(entry)
      const field = headerFields[text(reference.referenceType, 'default')]
      if (field) {
        defined.add(field)
        readStory(value, field, reference, sourceStory(text(reference.partName), 'header'), model, lists, claimed, sectionId)
      }
    }
    for (const entry of array(section.footerSections)) {
      const reference = record(entry)
      const field = footerFields[text(reference.referenceType, 'default')]
      if (field) {
        defined.add(field)
        readStory(value, field, reference, sourceStory(text(reference.partName), 'footer'), model, lists, claimed, sectionId)
      }
    }
    // Each omitted native reference inherits that specific previous story.
    // Keep its local override empty so later edits of the previous section remain observable.
    value.storyLinkToPrevious = Object.fromEntries(DOCUMENT_STORY_KEYS.map(story => [story, index > 0 && !defined.has(story)]))
    value.linkToPrevious = index > 0 && DOCUMENT_STORY_KEYS.every(story => value.storyLinkToPrevious![story])
    result[sectionId] = value
  }
  if (data.dormantStoryOwners !== undefined) {
    if (!Array.isArray(data.dormantStoryOwners) || data.dormantStoryOwners.length > 100_000) throw new RangeError('休眠故事区数量超过协议预算。')
    const hosts = new Set<string>()
    for (const raw of data.dormantStoryOwners) {
      const owner = record(raw), reference = record(owner.reference), source = record(owner.source)
      const index = owner.sectionIndex, story = owner.story
      if (!Number.isSafeInteger(index) || Number(index) <= 0 || Number(index) >= layout.length
        || !DOCUMENT_STORY_KEYS.includes(story as DocumentPageField['story'])
        || typeof reference.partName !== 'string' || !reference.partName || source.partName !== reference.partName || source.story !== story) {
        throw new TypeError('休眠故事区的当前节、部件或类型无效。')
      }
      const sectionId = sectionBreaks[Number(index) - 1]?.id
      const section = sectionId ? result[sectionId] : undefined
      if (!sectionId || !section || section.storyLinkToPrevious?.[story as DocumentPageField['story']] !== true
        || hosts.has(sectionId + ':' + String(story))) throw new RangeError('休眠故事区不对应唯一的实际关联内容区。')
      hosts.add(sectionId + ':' + String(story))
      const kind = String(story).endsWith('Footer') || story === 'footer' ? 'footer' : 'header'
      const block = sourceStory(reference.partName, kind)
      if (!block) throw new RangeError('休眠故事区没有从当前原生部件提取的块树。')
      readStory(section, story as DocumentPageField['story'], reference, block, model, lists, claimed, sectionId)
      const content = section.storyContent?.[story as DocumentPageField['story']]
      if (content) content.metadata = { ...content.metadata, officeStoredStoryOwner: { version: 1, ...source } }
    }
  }
  return result
}

/** Old internal snapshots retain the parsed native tree alongside their flat
 * story cache. Recover that tree before the first edit without reparsing XML. */
export function upgradeDocumentLegacyStoryBlocks(model: DocumentModel): DocumentModel {
  const source = record(model.metadata?.source)
  if (!Array.isArray(source.blocks) || !Array.isArray(source.sectionLayout)) return model
  const eligible: Array<{ sectionId: string; story: DocumentPageField['story']; content: DocumentStoryContent }> = []
  const canonical = (value: unknown): string => Array.isArray(value) ? '[' + value.map(canonical).join(',') + ']'
    : value && typeof value === 'object' ? '{' + Object.keys(value).filter(key => Reflect.get(value, key) !== undefined).sort()
      .map(key => JSON.stringify(key) + ':' + canonical(Reflect.get(value, key))).join(',') + '}' : JSON.stringify(value) ?? 'undefined'
  for (const [sectionId, section] of Object.entries(model.sectionHeaderFooters ?? {})) for (const story of DOCUMENT_STORY_KEYS) {
    const content = section.storyContent?.[story]
    if (!content || content.blocks !== undefined) continue
    const retained = record(content.metadata?.officeSource)
    if (retained.version !== 1 || typeof retained.xml !== 'string') continue
    const baseline = { text: section[story] ?? '',
      runs: content.runs.map(({ id: _id, metadata, ...run }) => ({ ...run, ...(typeof metadata?.link === 'string' ? { href: metadata.link } : {}) })),
      paragraphs: content.paragraphs.map(({ metadata: _metadata, ...paragraph }) => paragraph),
      fields: (section.pageFields ?? []).filter(field => field.story === story).map(({ story: _story, metadata, ...field }) => ({ ...field,
        ...(metadata?.officeStoryFieldCache !== undefined ? { cachedRuns: metadata.officeStoryFieldCache } : {}) })), locks: content.locks ?? [] }
    if (canonical(retained.baseline) === canonical(baseline)) eligible.push({ sectionId, story, content })
  }
  if (!eligible.length) return model
  const claimed = parsedDocumentBlockOwnership(model.blocks)
  for (const section of Object.values(model.sectionHeaderFooters ?? {})) for (const content of Object.values(section.storyContent ?? {})) {
    for (const id of parsedDocumentBlockOwnership(content?.blocks ?? [])) claimed.add(id)
  }
  const markers = parsedSectionMarkers(source, model.blocks, model)
  // Removed or ambiguous sections have no local target. Their original
  // dormant parts stay in the retained snapshot. Fresh imports still require
  // a valid unique owner for every dormant part.
  const retained = source.dormantStoryOwners
  const recoverySource = Array.isArray(retained) ? { ...source, dormantStoryOwners: retained.filter(raw => {
    const index = record(raw).sectionIndex
    return typeof index !== 'number' || !Number.isSafeInteger(index) || index <= 0 || index > markers.length
      || markers[index - 1] !== undefined
  }) } : source
  const restored = normalizeSectionHeaderFooters(recoverySource, markers, model, documentNumberingIndex(source.numberingDefinitions), claimed)
  let result: DocumentModel | undefined
  for (const { sectionId, story, content } of eligible) {
    const replacement = restored[sectionId]?.storyContent?.[story]
    if (!replacement?.blocks) continue
    // Local IDs can be reused after a section is removed. The original part
    // and its relationships must still describe this exact flat story.
    const previous = record(content.metadata?.officeSource), candidate = record(replacement.metadata?.officeSource)
    if (previous.xml !== candidate.xml || previous.relationshipsXml !== candidate.relationshipsXml) continue
    const owner = record(content.metadata?.officeStoryBlockSource).partName
    if (owner !== undefined && owner !== record(replacement.metadata?.officeStoryBlockSource).partName) continue
    result ??= cloneModel(model)
    const section = result.sectionHeaderFooters![sectionId]!
    section.storyContent = { ...section.storyContent, [story]: { ...replacement, metadata: { ...content.metadata, ...replacement.metadata } } }
    section[story] = restored[sectionId]![story]
    section.pageFields = [...(section.pageFields ?? []).filter(field => field.story !== story),
      ...(restored[sectionId]!.pageFields ?? []).filter(field => field.story === story)]
  }
  return result ?? model
}

function readStory(section: DocumentSectionHeaderFooter, story: DocumentPageField['story'], reference: Record<string, unknown>, rawStory: Record<string, unknown> | undefined,
  model: DocumentModel, lists: ReturnType<typeof documentNumberingIndex>, claimed: Set<string>, sectionId: string) {
  const content = record(reference.storyText)
  const positioned = typeof content.text === 'string'
  section[story] = positioned ? text(content.text) : text(rawStory?.content)
  const fields = array(positioned ? content.fields : reference.pageFields)
  for (const [fieldIndex, raw] of fields.entries()) {
    const detail = record(raw)
    const field = text(positioned ? detail.field : raw)
    if (field !== 'PAGE' && field !== 'NUMPAGES' && field !== 'DATE' && field !== 'TIME') continue
    if (positioned && typeof detail.offset !== 'number') throw new RangeError('页眉页脚字段偏移无效。')
    validateStorySourceFormat(detail.sourceFormat)
    const textStyle = detail.textStyle && typeof detail.textStyle === 'object'
      ? documentStoryTextStyle(normalizeRun({ text: '', style: detail.textStyle }, story+'-field'), documentStoryDefaultStyle(model).text) : undefined
    const cachedRuns = detail.cachedRuns === undefined ? undefined : normalizeStoryFieldCachedRuns(detail.cachedRuns, story+'-field-'+fieldIndex+'-cache', model)
    for (const key of ['locked', 'dirty', 'containsNestedFields'] as const) if (detail[key] !== undefined && typeof detail[key] !== 'boolean') throw new TypeError(`页眉页脚字段 ${key} 必须为布尔值。`)
    const normalizedField: DocumentPageField = positioned ? { story, field, offset: finite(detail.offset), instruction: text(detail.instruction), cachedResult: text(detail.cachedResult),
      ...(textStyle ? { textStyle } : {}),
      ...(typeof detail.dirty === 'boolean' ? { dirty: detail.dirty } : {}),
      ...(typeof detail.locked === 'boolean' ? { locked: detail.locked } : {}), ...(typeof detail.containsNestedFields === 'boolean' ? { containsNestedFields: detail.containsNestedFields } : {}),
      ...(detail.sourceFormat !== undefined || cachedRuns !== undefined ? { metadata: { source: detail,
        ...(textStyle ? { officeStoryStyleBaseline: { ...textStyle } } : {}), ...(cachedRuns ? { officeStoryFieldCache: { version: 1, runs: cachedRuns } } : {}) } } : {}) } : { story, field }
    documentStoryFieldCache(normalizedField)
    section.pageFields?.push(normalizedField)
  }
  if (Array.isArray(content.runs) && Array.isArray(content.paragraphs)) {
    const rich: DocumentStoryContent = {
      runs: content.runs.map((raw, index) => {
        const source = record(raw), run = normalizeRun(raw, story+'-run-'+index)
        validateStorySourceFormat(source.sourceFormat)
        if (source.sourceFormat !== undefined) run.metadata = { ...run.metadata, officeStoryStyleBaseline: documentStoryTextStyle(run, documentStoryDefaultStyle(model).text) }
        return run
      }),
      paragraphs: content.paragraphs.map(raw => {
        const paragraph = record(raw)
        if (typeof paragraph.startOffset !== 'number' || typeof paragraph.endOffset !== 'number') throw new RangeError('页眉页脚段落偏移无效。')
        validateStorySourceFormat(paragraph.sourceFormat)
        const style = normalizeParagraphStyle({ ...record(paragraph.style), ...(typeof paragraph.wordWrap === 'boolean' ? { wordWrap: paragraph.wordWrap } : {}) })
        return { startOffset: paragraph.startOffset, endOffset: paragraph.endOffset,
          style,
          metadata: { source: paragraph, ...(paragraph.sourceFormat !== undefined ? { officeStoryParagraphStyleBaseline: { ...style } } : {}) } }
      }),
    }
    if (content.locks !== undefined) {
      if (!Array.isArray(content.locks)) throw new RangeError('页眉页脚内容锁无效。')
      rich.locks = array(content.locks).map(raw => {
        const lock = record(raw)
        if (typeof lock.id !== 'string' || typeof lock.startOffset !== 'number' || typeof lock.endOffset !== 'number'
          || lock.lock !== 'contentLocked' && lock.lock !== 'sdtLocked' && lock.lock !== 'sdtContentLocked') throw new RangeError('页眉页脚内容锁无效。')
        return { id: lock.id, startOffset: lock.startOffset, endOffset: lock.endOffset, lock: lock.lock } satisfies DocumentStoryLock
      })
    }
    validateDocumentStoryContent(rich, section[story])
    validateDocumentStoryLocks(rich.locks, storyBuffer(section, story).value)
    const baseline = {
      text: section[story],
      runs: rich.runs.map(({ id: _id, metadata, ...run }) => {
        const { positionedTab } = record(metadata?.univerTextStyle)
        return { ...run, ...(typeof metadata?.link === 'string' ? { href: metadata.link } : {}),
          ...(positionedTab !== undefined ? { positionedTab } : {}) }
      }),
      paragraphs: rich.paragraphs.map(({ metadata: _metadata, ...paragraph }) => paragraph),
      fields: (section.pageFields ?? []).filter(field => field.story === story).map(({ story: _story, metadata, ...field }) => ({ ...field,
        ...(metadata?.officeStoryFieldCache !== undefined ? { cachedRuns: metadata.officeStoryFieldCache } : {}) })),
      locks: rich.locks ?? [],
    }
    if (typeof content.sourceXml === 'string') rich.metadata = { officeSource: { version: 1, xml: content.sourceXml,
      ...(typeof content.relationshipsXml === 'string' ? { relationshipsXml: content.relationshipsXml } : {}),
      ...(content.nativePackage !== undefined ? { nativePackage: cloneModel(content.nativePackage) } : {}),
      unsupportedFeatures: array(content.unsupportedFeatures).filter(feature => typeof feature === 'string'), baseline } }
    section.storyContent = { ...section.storyContent, [story]: rich }
  }
  if (rawStory && Array.isArray(rawStory.children)) {
    const previous = section.storyContent?.[story], oldBuffer = storyBuffer(section, story).value
    const parsed = normalizeParsedDocumentBlockGroup(rawStory.children, `${sectionId}-${story}`, (raw, id) => normalizeBlock(raw, id, lists))
    projectParsedDocumentFieldRanges(parsed)
    const owned = claimParsedDocumentStoryBlocks(parsed, claimed)
    const projection = projectDocumentStoryBlocks({ ...previous, blocks: owned.blocks, runs: previous?.runs ?? [], paragraphs: previous?.paragraphs ?? [],
      metadata: { ...previous?.metadata, officeStoryBlockSource: { version: 1, partName: text(reference.partName), sourceRefs: rawStory.sourceRefs,
        ...(owned.copied ? { copiedSharedPart: true } : {}) } } })
    section[story] = projection.text
    section.storyContent = { ...section.storyContent, [story]: projection.content }
    section.pageFields = [...(section.pageFields ?? []).filter(field => field.story !== story), ...projection.pageFields.map(field => ({ ...field, story }))]
    const buffer = storyBuffer(section, story).value
    if (previous?.locks?.length && buffer !== oldBuffer) throw new RangeError('页眉页脚块树与原始内容锁坐标不一致；不能将锁应用到其他文本。')
    validateDocumentStoryLocks(projection.content.locks, buffer)
  }
}

function normalizeStoryFieldCachedRuns(value: unknown, id: string, model: DocumentModel): InlineRun[] {
  if (!Array.isArray(value)) throw new TypeError('页眉页脚字段缓存运行必须为数组。')
  return value.map((raw, index) => {
    const source = record(raw)
    if (typeof source.text !== 'string') throw new TypeError('页眉页脚字段缓存文本无效。')
    validateStorySourceFormat(source.sourceFormat)
    const run = normalizeRun(raw, id+'-'+index)
    if (source.sourceFormat !== undefined) run.metadata = { ...run.metadata, officeStoryStyleBaseline: documentStoryTextStyle(run, documentStoryDefaultStyle(model).text) }
    return run
  })
}

function validateStorySourceFormat(value: unknown): void {
  if (value === undefined) return
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw new TypeError('页眉页脚源格式片段无效。')
  const format = record(value)
  if (format.version !== 1
    || format.propertiesXml !== undefined && typeof format.propertiesXml !== 'string'
    || format.paragraphStyleId !== undefined && (typeof format.paragraphStyleId !== 'string' || !format.paragraphStyleId)
    || !format.namespaces || typeof format.namespaces !== 'object' || Array.isArray(format.namespaces)
    || Object.values(record(format.namespaces)).some(namespace => typeof namespace !== 'string')) throw new TypeError('页眉页脚源格式片段版本或命名空间无效。')
}

function normalizeDocumentComments(value: unknown, blocks: DocumentBlock[]): Record<string, DocumentThreadComment> | undefined {
  const rawComments = array(value).map(record)
  if (!rawComments.length) return undefined
  const paragraphs: DocumentBlock[] = []
  const visit = (items: DocumentBlock[]): void => {
    for (const block of items) {
      const table = tableForBlock(block)
      if (table) { for (const row of table.rows) for (const cell of row.cells) visit(cell.blocks) }
      else paragraphs.push(block)
    }
  }
  visit(blocks)
  const validBoundary = (text: string, offset: number): boolean => {
    const previous = text.charCodeAt(offset - 1), next = text.charCodeAt(offset)
    return !(previous >= 0xD800 && previous <= 0xDBFF && next >= 0xDC00 && next <= 0xDFFF)
  }
  const comments: Record<string, DocumentThreadComment> = {}
  for (const raw of rawComments) {
    if (raw.parentId !== undefined && raw.parentId !== null) continue
    const id = text(raw.id)
    if (!id) continue
    const anchor = array(raw.targets).flatMap(targetValue => {
      const target = record(targetValue)
      if (text(target.story, 'body') !== 'body') return []
      const nodeId = text(target.nodeId)
      const block = paragraphs.find(candidate => candidate.id === nodeId)
        ?? paragraphs.find(candidate => array(record(candidate.metadata.source).sourceRefs).some(ref => text(record(ref).nodeId) === nodeId))
      if (!block) return []
      const sourceStart = optionalNumber(target.start), sourceEnd = optionalNumber(target.end)
      if (sourceStart === undefined || sourceEnd === undefined || !Number.isSafeInteger(sourceStart) || !Number.isSafeInteger(sourceEnd) || sourceStart < 0 || sourceEnd < sourceStart) return []
      const projection = parsedDocumentTextProjection(block)
      const rank = (value: unknown): number | undefined => {
        if (value === undefined) return undefined
        if (typeof value !== 'number' || !Number.isSafeInteger(value) || value < 0) throw new TypeError('导入批注的注释引用序号必须为非负安全整数。')
        return value
      }
      const startNoteReferenceCount = rank(target.startNoteReferenceCount), endNoteReferenceCount = rank(target.endNoteReferenceCount)
      if (sourceStart === sourceEnd && startNoteReferenceCount !== undefined && endNoteReferenceCount !== undefined && startNoteReferenceCount > endNoteReferenceCount) {
        throw new RangeError('导入批注的注释引用序号端点顺序相反。')
      }
      const startOffset = projection.mapBoundary(sourceStart, startNoteReferenceCount), endOffset = projection.mapBoundary(sourceEnd, endNoteReferenceCount)
      if (startOffset === undefined || endOffset === undefined) {
        if (startNoteReferenceCount !== undefined || endNoteReferenceCount !== undefined) throw new RangeError('导入批注的注释引用序号与原始段落位置不一致。')
        return []
      }
      const references = documentNoteReferenceOffsets(block.runs)
      const startRank = assertDocumentNoteReferenceBoundaryRank(references, startOffset, startNoteReferenceCount)
      const endRank = assertDocumentNoteReferenceBoundaryRank(references, endOffset, endNoteReferenceCount)
      if (startOffset > endOffset || startOffset === endOffset && startRank > endRank) throw new RangeError('导入批注映射后的注释引用端点顺序相反。')
      const sourceText = block.runs.map(run => run.text).join('')
      if (startOffset > sourceText.length || !validBoundary(sourceText, startOffset) || !validBoundary(sourceText, endOffset)) return []
      const anchorText = sourceText.slice(startOffset, endOffset)
      if (!anchorText && endOffset !== startOffset) return []
      return [{ blockId: block.id, startOffset, endOffset: startOffset + anchorText.length, text: anchorText,
        ...(startNoteReferenceCount === undefined ? {} : { startNoteReferenceCount }),
        ...(endNoteReferenceCount === undefined ? {} : { endNoteReferenceCount }),
      }]
    })
    const rootMessage = importedCommentMessage(raw, id)
    const replies = rawComments.filter(reply => String(reply.parentId ?? '') === id).map(reply => importedCommentMessage(reply, text(reply.id)))
    const messages = [rootMessage, ...replies]
    const date = rootMessage.createdAt
    comments[`docx-comment-${id}`] = {
      id: `docx-comment-${id}`,
      anchor,
      referenceText: anchor.map(segment => segment.text).join('\n'),
      messages,
      resolved: raw.resolved === true,
      createdAt: date,
      updatedAt: messages.map(message => message.updatedAt ?? message.createdAt).sort().at(-1) ?? date,
      metadata: { importedCommentId: id },
    }
  }
  return Object.keys(comments).length ? comments : undefined
}

function importedCommentMessage(raw: Record<string, unknown>, id: string): DocumentCommentMessage {
  const authorName = text(raw.author, 'Unknown author')
  const createdAt = text(raw.date, '1970-01-01T00:00:00.000Z')
  return {
    id: `docx-message-${id}`,
    authorId: `docx-author-${authorName}`,
    authorName,
    text: text(raw.text),
    createdAt,
  }
}

function normalizeGlossaryEntries(input: unknown, numbering: unknown): DocumentGlossaryEntry[] {
  if (!Array.isArray(input)) throw new TypeError('原生文档部件索引须为数组。')
  const ids = new Set<string>()
  const lists = documentNumberingIndex(numbering)
  return input.map(raw => {
    const entry = record(raw)
    const id = entry.id
    if (typeof id !== 'string' || !id.trim() || ids.has(id) || typeof entry.name !== 'string' || !entry.name.trim()
      || !Array.isArray(entry.blocks)) throw new TypeError('原生文档部件的身份、名称或内容无效。')
    const nativeIndex = entry.nativeIndex
    if (nativeIndex !== undefined && (typeof nativeIndex !== 'number' || !Number.isSafeInteger(nativeIndex) || nativeIndex < 0)) {
      throw new TypeError('原生文档部件的位置无效。')
    }
    ids.add(id)
    const blocks = entry.blocks.flatMap((block, index) => {
      const fallback = `${id}-block-${index}`
      return normalizeParsedDocumentBlockGroup([record(block)], fallback, (value, blockId) => normalizeBlock(value, blockId, lists, `${id}:`), fallback)
    })
    projectParsedDocumentFieldRanges(blocks)
    documentTextFieldRanges({ blocks })
    return {
      id, name: entry.name, blocks,
      ...(nativeIndex === undefined ? {} : { nativeIndex }),
      ...(typeof entry.gallery === 'string' ? { gallery: entry.gallery } : {}),
      ...(typeof entry.category === 'string' ? { category: entry.category } : {}),
      ...(typeof entry.description === 'string' ? { description: entry.description } : {}),
    }
  })
}

export function normalizeDocument(envelope: ParseEnvelope, fallbackUnitId?: string): DocumentModel {
  const data = envelope.payload.data
  validateDocumentOfficeSource(data.officeSource, envelope.format)
  if (data.defaultStyle !== undefined && data.officeSource?.resourceErrors?.length) {
    throw new TypeError('文档默认样式含有未解决的源资源错误。')
  }
  const result = createBlankDocument()
  if (data.customXmlParts !== undefined) result.customXmlParts = normalizeDocumentCustomXmlParts(data.customXmlParts)
  const id = text(data.documentId, fallbackUnitId ?? crypto.randomUUID())
  result.id = id
  result.name = envelope.fileName
  result.blocks = []
  const defaultStyle = normalizeDefaultStyle(data.defaultStyle)
  if (defaultStyle) result.defaultStyle = defaultStyle
  else delete result.defaultStyle
  const stories: Record<string, unknown[]> = {}
  const lists = documentNumberingIndex(data.numberingDefinitions)
  for (const [index, source] of array(data.blocks).entries()) {
    const raw = record(source)
    const story = text(record(array(raw.sourceRefs)[0]).story, 'body')
    if (story !== 'body' || raw.type === 'header' || raw.type === 'footer' || raw.type === 'watermark') {
      const key = raw.type === 'header' || raw.type === 'footer' ? text(raw.type) : story
      ;(stories[key] ??= []).push(raw)
      continue
    }
    const fallbackId = id+'-block-'+index
    result.blocks.push(...normalizeParsedDocumentBlockGroup([raw], fallbackId, (raw, fallback) => normalizeBlock(raw, fallback, lists), fallbackId))
  }
  if (!result.blocks.length) result.blocks = createBlankDocument().blocks
  projectParsedDocumentFieldRanges(result.blocks)
  documentTextFieldRanges(result)
  const claimed = parsedDocumentBlockOwnership(result.blocks)
  const breaks = parsedSectionMarkers(data, result.blocks)
  result.sectionHeaderFooters = normalizeSectionHeaderFooters(data, breaks, result, lists, claimed)
  array(data.sectionLayout).forEach((raw, index) => {
    const section = record(raw)
    const distance = (val: unknown) => typeof val === 'number' && Number.isFinite(val) && val >= 0
    const setup = {
      ...normalizeParsedDocumentSectionGeometry(section.geometry),
      ...(distance(section.marginHeader) ? { marginHeader: Number(section.marginHeader) } : {}),
      ...(distance(section.marginFooter) ? { marginFooter: Number(section.marginFooter) } : {}),
      ...parsedDocumentSectionNoteSetup(section, index === 0 ? 'first' : breaks[index - 1]?.id ?? 'unresolved-section'),
    }
    if (!Object.keys(setup).length) return
    if (index === 0) {
      result.sectionSetup = { ...result.sectionSetup, ...setup }
      for (const key of ['width', 'height', 'marginTop', 'marginRight', 'marginBottom', 'marginLeft'] as const) {
        const measurement = setup[key]
        if (measurement !== undefined) result.page[key] = measurement
      }
    }
    else {
      const marker = breaks[index - 1]?.sectionBreak
      if (marker) marker.setup = { ...marker.setup, ...setup }
    }
  })
  normalizeParsedDocumentNotes(result, data, stories, (raw, fallback) => normalizeBlock(raw, fallback, lists), claimed,
    value => documentStoryTextStyle(normalizeRun({ text: '', style: value }, 'parsed-note-reference-style'), documentStoryDefaultStyle(result).text))
  // Number only after every real host and section setting exists. Native ranges
  // are then projected from their XML boundary order onto the final label text.
  renumberDocumentNotes(result)
  projectParsedDocumentFieldRanges(result.blocks)
  projectParsedDocumentNoteStories(result)
  documentTextFieldRanges(result)
  result.comments = normalizeDocumentComments(data.comments, result.blocks)
  result.modified = false
  result.wordCount = result.blocks.reduce((count, block) => count+block.runs.reduce((sum, run) => sum+run.text.length, 0), 0)
  const { documentCompatibility, documentTocStyleSource, documentMailMergeConnection, documentRevisions, documentAuthorProperties, customXmlParts: _customXmlParts, nativeContentControls: _nativeContentControls, glossaryEntries, glossaryNumberingDefinitions, nativeBookmarks: _nativeBookmarks,
    nativeBookmarkSource: _nativeBookmarkSource, dormantStoryOwners: _dormantStoryOwners, nativeStoryOwnerSource: _nativeStoryOwnerSource, documentWatermark: _documentWatermark,
    documentShapes: _documentShapes, documentCharts: _documentCharts, documentDrawingState: _documentDrawingState, documentDrawingCarrierSources: _documentDrawingCarrierSources,
    nativeDocumentDrawings: _nativeDocumentDrawings, nativeEmbeddingAnchors: _nativeEmbeddingAnchors, ...source } = data
  // The original section array never follows later insertions or moves. Bind
  // retained XML to the imported marker once, without copying or parsing XML.
  const sectionOwners = array(data.sectionLayout).map((_, index) => index === 0 ? 'first' : breaks[index - 1]?.id ?? null)
  const nativeGeometry = array(data.sectionLayout).map(section => record(record(section).geometry)).filter(geometry => geometry.version === 1)
  const partialGeometry = nativeGeometry.some(geometry => array(geometry.unsupportedFeatures).length)
  const documentGlossaryEntries = glossaryEntries === undefined ? undefined : normalizeGlossaryEntries(glossaryEntries, glossaryNumberingDefinitions)
  const authorProperties = record(documentAuthorProperties)
  const authorProps = (key: string) => {
    const name = authorProperties[key]
    return typeof name === 'string' && name.length && !/\p{Cc}/u.test(name) && new TextEncoder().encode(name).length <= 1024 ? name : undefined
  }
  const creator = authorProps('creator'), lastModifiedBy = authorProps('lastModifiedBy')
  result.metadata = {
    ...(creator ? { creator } : {}), ...(lastModifiedBy ? { lastModifiedBy } : {}),
    // Real data-source parts have one authoritative owner, avoiding duplicate snapshot XML.
    source, stories, format: envelope.format, parserVersion: envelope.parserVersion,
    ...(sectionOwners.length ? { officeSectionLayoutOwners: { version: 1, ids: sectionOwners } } : {}),
    ...(documentCompatibility === undefined ? {} : { documentCompatibility: normalizeDocumentCompatibility(documentCompatibility) }),
    ...(documentTocStyleSource === undefined ? {} : { documentTocStyleSource: normalizeDocumentTocStyleSource(documentTocStyleSource) }),
    ...(documentMailMergeConnection === undefined ? {} : { documentMailMergeConnection: normalizeDocumentMailMergeConnection(documentMailMergeConnection) }),
    ...(data.documentDrawingCarrierSources === undefined ? {} : { documentDrawingCarrierSources: normalizeDocumentDrawingCarrierSources(data.documentDrawingCarrierSources) }),
    ...(documentGlossaryEntries === undefined ? {} : { documentGlossaryEntries,
      documentGlossaryNativeIndices: documentGlossaryEntries.flatMap(entry => entry.nativeIndex === undefined ? [] : [entry.nativeIndex]) }),
    geometryStatus: nativeGeometry.length ? partialGeometry ? 'native-section-geometry-partial' : 'native-section-geometry' : data.geometryStatus,
    geometryNote: nativeGeometry.length
      ? '使用当前原生节、纸张和逐栏几何；未映射属性保留来源，尚待完整验收。'
      : 'StructuredDocument 尚未提供可核实的原生节几何；使用默认页面并保留原数据。',
  }
  // Only project a typed kind. Word's signed spacing stays in the native
  // source until its conversion to a character width is known.
  array(data.sectionLayout).forEach((value, index) => {
    const geometry = record(record(value).geometry), gridType = geometry.gridType
    if (geometry.version !== 1 || gridType === undefined) return
    if (gridType !== 0 && gridType !== 1 && gridType !== 2 && gridType !== 3) throw new TypeError('原生文档节网格类型无效。')
    const descriptor = { gridType, officeStudio: { nativeGridType: gridType } }
    if (index === 0) result.metadata!.univerBodyFirstSectionSource = descriptor
    else {
      const marker = breaks[index - 1]
      if (marker) marker.metadata.univerBodySectionSource = descriptor
    }
  })
  const nativeControls = normalizeNativeDocumentContentControls(result, data.nativeContentControls, {
    shapes: new Set(array(data.documentShapes).map(value => text(record(value).id)).filter(Boolean)),
    charts: new Set(array(data.documentCharts).map(value => text(record(value).id)).filter(Boolean)),
    state: data.documentDrawingState,
  })
  if (nativeControls) result.metadata.nativeContentControlSource = nativeControls
  if (data.nativeStoryOwnerSource !== undefined) {
    const retained = record(data.nativeStoryOwnerSource)
    if (retained.version !== 1 || !Array.isArray(retained.unmapped) || retained.unmapped.length > 100_000
      || new TextEncoder().encode(JSON.stringify(retained)).byteLength > 4 * 1024 * 1024) throw new TypeError('原生故事区关联来源无效或超过预算。')
    result.metadata.nativeStoryOwnerSource = cloneModel(retained)
  }
  const nativeBookmarks = normalizeNativeDocumentBookmarks(result, data.nativeBookmarks)
  if (nativeBookmarks || data.nativeBookmarkSource) result.metadata.nativeBookmarkSource = {
    version: 1, hydratedCount: nativeBookmarks?.hydratedCount ?? 0,
    unmapped: [...nativeBookmarkRetainedSource(data.nativeBookmarkSource), ...(nativeBookmarks?.unmapped ?? [])],
  }
  const structures = normalizeDocumentStructures(result)
  if (structures) result.metadata.nativeStructureSource = structures
  assertHydratedDocumentBookmarks(result)
  result.metadata.nativeTocHydration = hydrateDocumentTocsFromNativeFields(result)
  if (data.documentWatermark !== undefined) applyImportedDocumentWatermark(result, data.documentWatermark)
  if (data.documentShapes !== undefined || data.documentCharts !== undefined || data.documentDrawingState !== undefined) applyImportedDocumentShapes(result, data.documentShapes, data.documentDrawingState, (value, shapeId) => normalizeDocument({ ...envelope,
    payload: { ...envelope.payload, data: { ...record(value), documentId: `shape-text-${shapeId}`,
      ...(data.officeSource === undefined ? {} : { officeSource: data.officeSource }), ...(data.defaultStyle === undefined ? {} : { defaultStyle: data.defaultStyle }) } } }), data.documentCharts)
  if (data.nativeDocumentDrawings !== undefined) result.metadata.nativeDocumentDrawings = JSON.parse(JSON.stringify(data.nativeDocumentDrawings))
  // Restore after all stored stories and notes have their final editable blocks.
  restoreNativeDocumentEmbedAnchors(result, data.nativeEmbeddingAnchors)
  hydrateNativeDocumentOfficeEmbeds(result, child => child.model === 'spreadsheet' ? normalizeWorkbook(child) : normalizeDocument(child))
  applyImportedDocumentRevisions(result, documentRevisions, normalizeRun, (block, id) => normalizeBlock(block, id, lists))
  captureNativeWatermarkStoryBaselines(result)
  return result
}
