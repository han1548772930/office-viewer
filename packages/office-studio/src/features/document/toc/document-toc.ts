import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import type { DocumentSelection } from '../model/document-model'
import { blockAtPoint, createParagraph, createRun, documentId, orderedSelection, reconcileDocumentLatexBlockMarker, runText, sameTarget, sliceRuns, textTargets, type DocumentPoint, type DocumentRun } from '../model/document-model'
import { documentDefaultStyle } from '../model/document-default-style'
import { documentRunStyleAt, splitDocumentRunRange } from '../model/document-run-range'
import { clearBlockNumbering } from '../model/document-numbering'
import { isDocumentTextBoundary, remapDocumentStoryFieldRuns } from '../model/document-story'
import { documentFieldLocked, documentFieldRetainsNestedFields, documentTextFieldParagraphs, documentTextFieldRangeContainsNested, documentTextFieldRangeIntersects, documentTextFieldRanges, documentTextFieldRangesForMutation, documentTextFields, setDocumentTextFields, transformDocumentTextFieldsForBlockEdit, type DocumentTextField, type DocumentTextFieldParagraph, type DocumentTextFieldRange } from '../model/document-text-fields'
import { transformContentControlsForBlockEdit, validateDocumentContentControlRanges } from '../services/content-controls'
import { transformDocumentCommentAnchorsForTextEdit } from '../comments/document-comment-anchors'
import { applyDocumentTocMutation, documentTocMutationModel, prepareDocumentTocBlockMutation, reconcileDocumentTocFieldParents, type DocumentTocMutationPlan } from './document-toc-edit'
import { clearDocumentImageAtomStyleMetadata } from '../images/document-image-atom'
import { isolateDocumentTocResult } from './document-toc-partial-range'
import { prepareDocumentTocNativeNestedFields } from './document-toc-native-nested-fields'
import { hydrateDocumentTocsFromNativeFields } from './document-native-toc'
import { collectDocumentTocSourceHeadings, normalizeDocumentTocSources, type DocumentTocSources } from './document-toc-sources'
import { documentTocPageReference, documentTocPageReferenceResult, documentTocPageResultField, type DocumentTocPageLocations } from './document-toc-instructions'
import { documentTocNumberPictureResolver } from './document-toc-number-picture-source'
import { documentNativeTocEntryFormat } from './document-toc-native-style'
import { documentNativeTocHyperlinkFont, documentTocStyleSource } from './document-toc-native-font'
import { documentNoTabHangIndent } from '../model/document-compatibility'
import { documentFieldNumberPicture } from '../model/document-field-number-picture'
import { ensureDocumentTocSourceBookmarks } from './document-toc-source-bookmarks'
import { documentFieldInstructionPacket, mapDocumentFieldInstructionPacket, withDocumentFieldInstructionPacket } from '../model/document-field-instruction-packet'
import { assertDocumentNoteReferenceBoundaryRank } from '../model/document-note-boundary'
import { documentTextFieldTopologyParents } from '../model/document-text-field-topology'
export { applyDocumentTocMutation, type DocumentTocMutationPlan } from './document-toc-edit'
export { documentTocPageLocations } from './document-toc-page-locations'
export type { DocumentTocPageLocation, DocumentTocPageLocations } from './document-toc-instructions'
export type { DocumentTocSources } from './document-toc-sources'

export type DocumentTocFormat = 'fromTemplate' | 'classic' | 'modern' | 'simple'
export type DocumentTocTabLeader = 'none' | 'dots' | 'dashes' | 'underline'
export type DocumentTocUpdateMode = 'pageNumbersOnly' | 'all'

export interface DocumentTocOptions {
  levels: number
  /** Native TOC \\o ranges can start above outline level one. */
  minimumLevel?: number
  /** Native TOC \\n can suppress individual outline levels. */
  hiddenPageNumberLevels?: number[]
  /** Native TOC \\p literal separator, retained when the result is rebuilt. */
  pageNumberSeparator?: string
  /** Native TOC \\w preserves tabs inside numbered heading text. */
  preserveTabs?: boolean
  showPageNumbers: boolean
  rightAlignPageNumbers: boolean
  tabLeader: DocumentTocTabLeader
  format: DocumentTocFormat
  /** Explicit native source selectors; omitted selectors use ordinary headings. */
  sources?: DocumentTocSources
}

export const DEFAULT_DOCUMENT_TOC_OPTIONS: DocumentTocOptions = {
  levels: 3,
  showPageNumbers: true,
  rightAlignPageNumbers: true,
  tabLeader: 'dots',
  format: 'fromTemplate',
}

export interface DocumentTocHeading {
  id: string
  text: string
  level: number
  /** Actual resolved marker and its separator, independent from authored heading text. */
  numberingPrefix?: string
  /** A tab-separated marker needs its own left stop before the page tab. */
  numberingText?: string
  numberingStyle?: Partial<Pick<DocumentRun, 'fontFamily' | 'eastAsiaFontFamily' | 'bold' | 'italic'>>
  /** TC entries have independent field identities, even within one paragraph. */
  paragraphId?: string
  sourceFieldId?: string
  sourceOffset?: number
  hidePageNumber?: boolean
}

export type DocumentTocPageNumbers = Readonly<Record<string, number | undefined>>

export type DocumentTocPageNumberUpdatePlan = DocumentTocMutationPlan

export interface DocumentNativeTocMetadata {
  fieldId: string
  instruction?: string
  hyperlinks: boolean
  fullUpdateUnavailableReason?: string
  pageUpdateUnavailableReason?: string
  pageHeadingIds?: Record<string, string>
}

export interface DocumentTocMetadata {
  id: string
  role: 'title' | 'entry'
  headingId?: string
  headingText?: string
  numberingPrefix?: string
  numberingText?: string
  /** Compatibility affecting the generated marker stop; retained with each entry. */
  numberingTabContext?: { noTabHangIndent?: boolean; resetEntryParagraphFormatting?: boolean; paragraphStyleId?: string; resolvedParagraphFormatting?: boolean }
  titleText?: string
  level?: number
  pageNumber?: number
  /** A Roman, ordinal or relative PAGEREF result is distinct from its numeric label. */
  pageText?: string
  headingParagraphId?: string
  headingOffset?: number
  headingBookmark?: string
  sourceFieldId?: string
  hidePageNumber?: boolean
  options?: DocumentTocOptions
  native?: DocumentNativeTocMetadata
}

const TOC_METADATA_KEY = 'documentToc'

function normalizeTocOptions(options: Partial<DocumentTocOptions>): DocumentTocOptions {
  const showPageNumbers = options.showPageNumbers ?? true
  const minimumLevel = typeof options.minimumLevel === 'number' && Number.isFinite(options.minimumLevel)
    ? Math.min(9, Math.max(1, Math.trunc(options.minimumLevel))) : 1
  return {
    levels: typeof options.levels === 'number' && Number.isFinite(options.levels) ? Math.min(9, Math.max(minimumLevel, Math.trunc(options.levels))) : Math.max(minimumLevel, 3),
    ...(minimumLevel > 1 ? { minimumLevel } : {}),
    ...(options.hiddenPageNumberLevels?.length ? { hiddenPageNumberLevels: [...new Set(options.hiddenPageNumberLevels)].filter(level => Number.isInteger(level) && level >= 1 && level <= 9).sort((a, b) => a - b) } : {}),
    ...(typeof options.pageNumberSeparator === 'string' ? { pageNumberSeparator: options.pageNumberSeparator } : {}),
    ...(options.preserveTabs === true ? { preserveTabs: true } : {}),
    showPageNumbers,
    rightAlignPageNumbers: showPageNumbers && (options.rightAlignPageNumbers ?? true),
    tabLeader: options.tabLeader === 'none' || options.tabLeader === 'dashes' || options.tabLeader === 'underline' ? options.tabLeader : 'dots',
    format: options.format === 'classic' || options.format === 'modern' || options.format === 'simple' ? options.format : 'fromTemplate',
    ...(options.sources === undefined ? {} : { sources: normalizeDocumentTocSources(options.sources) }),
  }
}

export function documentTocShowsPageNumber(options: DocumentTocOptions, level: number): boolean {
  return options.showPageNumbers && !options.hiddenPageNumberLevels?.includes(level)
}

const tocSeparator = (options: DocumentTocOptions) => options.rightAlignPageNumbers ? '\t' : options.pageNumberSeparator ?? ' '

function tocMetadata(block: DocumentBlock): DocumentTocMetadata | undefined {
  const value = block.metadata[TOC_METADATA_KEY]
  if (!value || typeof value !== 'object') return undefined
  const metadata = value as Partial<DocumentTocMetadata>
  return typeof metadata.id === 'string' && (metadata.role === 'title' || metadata.role === 'entry')
    ? metadata as DocumentTocMetadata
    : undefined
}

/** Body paragraphs in every container share the same directory context. */
export function documentTocBlocks(model: DocumentModel, tocId?: string): DocumentBlock[] {
  return documentTextFieldParagraphs(model).flatMap(({ block }) => {
    const metadata = tocMetadata(block)
    return metadata && (tocId === undefined || metadata.id === tocId) ? [block] : []
  })
}

function tocPageLocation(locations: DocumentTocPageLocations, headingId: string, field?: DocumentTextField) {
  const target = field?.instruction && documentTocPageReference(field).target
  return target && (locations[target] ?? locations[target.normalize('NFC').toLocaleLowerCase('en-US')]) || locations[headingId]
}

function displayText(heading: DocumentTocHeading, options: DocumentTocOptions, pageText: string | undefined): string {
  if (!documentTocShowsPageNumber(options, heading.level) || heading.hidePageNumber || pageText === undefined) return heading.text
  return `${heading.text}${tocSeparator(options)}${pageText}`
}

export function buildDocumentTocInstruction(options: DocumentTocOptions): string {
  const normalized = normalizeTocOptions(options)
  const sources = normalized.sources
  const quote = (value: string) => `"${value.replaceAll('\\', '\\\\').replaceAll('"', '\\"')}"`
  return `TOC ${[...(!sources || sources.headings !== false ? [`\\o "${normalized.minimumLevel ?? 1}-${normalized.levels}"`] : []), '\\h', '\\z',
    ...(!sources || sources.outline ? ['\\u'] : []),
    ...(normalized.preserveTabs ? ['\\w'] : []),
    ...(sources?.styleMappings?.length ? [`\\t ${quote(sources.styleMappings.map(item => `${item.style},${item.level}`).join(','))}`] : []),
    ...(sources?.tc ? [`\\f${sources.tc.identifier === undefined ? '' : ` ${quote(sources.tc.identifier)}`}`,
      ...((sources.tc.minimumLevel ?? 1) !== 1 || (sources.tc.maximumLevel ?? 9) !== 9 ? [`\\l "${sources.tc.minimumLevel ?? 1}-${sources.tc.maximumLevel ?? 9}"`] : [])] : []),
    ...(!normalized.showPageNumbers ? ['\\n'] : []),
    ...(normalized.showPageNumbers && normalized.hiddenPageNumberLevels?.length
      ? normalized.hiddenPageNumberLevels.map(level => `\\n "${level}-${level}"`) : []),
    ...(normalized.showPageNumbers && !normalized.rightAlignPageNumbers
      ? [`\\p ${quote(normalized.pageNumberSeparator ?? ' ')}`] : [])].join(' ')}`
}

function pageReferenceInstruction(headingId: string): string {
  return `PAGEREF "${headingId.replaceAll('"', '\\"')}" \\h`
}

function pageFieldWithParent(field: DocumentTextField, parentFieldId: string): DocumentTextField {
  const source = field.metadata?.source
  return { ...field, metadata: { ...field.metadata, source: {
    ...(source !== null && typeof source === 'object' && !Array.isArray(source) ? source : {}),
    parentFieldId, nestedInInstruction: false,
  } } }
}

/** Generated results belong to the final restored TOC, including an outside owner. */
function assignGeneratedTocPageParents(model: DocumentModel, pageIds: ReadonlySet<string>, outerIds?: ReadonlySet<string>): void {
  if (!pageIds.size) return
  const ranges = documentTextFieldRangesForMutation(model)
  const outers = ranges.filter(range => range.field.field.toUpperCase() === 'TOC' && (!outerIds || outerIds.has(range.field.id)))
  for (const page of ranges.filter(range => pageIds.has(range.field.id))) {
    const parent = outers.filter(range => range.absoluteStart <= page.absoluteStart && range.absoluteEnd >= page.absoluteEnd)
      .sort((left, right) => left.absoluteEnd - left.absoluteStart - (right.absoluteEnd - right.absoluteStart))[0]
    if (!parent) continue
    setDocumentTextFields(page.block, documentTextFields(page.block).map(field => field.id === page.field.id ? pageFieldWithParent(field, parent.field.id) : field))
    setDocumentTextFields(parent.block, documentTextFields(parent.block).map(field => field.id === parent.field.id ? { ...field, containsNestedFields: true } : field))
  }
}

function installDocumentTocFields(blocks: DocumentBlock[], options: DocumentTocOptions, existingBlocks: readonly DocumentBlock[]): void {
  const entries = blocks.filter(block => tocMetadata(block)?.role === 'entry')
  if (!entries.length) return
  const oldOuterOwner = existingBlocks.find(block => documentTextFields(block).some(field => field.field.toUpperCase() === 'TOC'))
  const oldOuter = oldOuterOwner && documentTextFields(oldOuterOwner).find(field => field.field.toUpperCase() === 'TOC')
  const first = oldOuterOwner && tocMetadata(oldOuterOwner)?.role === 'title' ? blocks[0]! : entries[0]!
  const last = entries.at(-1)!
  const { endBlockId: _oldEndBlockId, ...template } = oldOuter ?? {}
  const outer = { ...cloneModel(template), id: oldOuter?.id ?? documentId('field'), field: 'TOC',
    instruction: oldOuter?.instruction ?? buildDocumentTocInstruction(options), startOffset: 0, endOffset: runText(last.runs).length,
    cachedResult: blocks.slice(blocks.indexOf(first)).map(block => runText(block.runs)).join('\n'),
    containsNestedFields: options.showPageNumbers && entries.some(block => tocMetadata(block)?.pageNumber != null),
    ...(first.id === last.id ? {} : { endBlockId: last.id }) }
  for (const block of blocks) setDocumentTextFields(block, [])
  setDocumentTextFields(first, [outer])
  for (const block of entries) {
    const metadata = tocMetadata(block)!
    if (!documentTocShowsPageNumber(metadata.options ?? options, metadata.level ?? 1) || metadata.hidePageNumber || metadata.pageNumber == null || !metadata.headingId) continue
    const previous = existingBlocks.find(old => tocMetadata(old)?.headingId === metadata.headingId)
    const oldPage = previous && documentTextFields(previous).find(field => documentTocPageResultField(field)
      && !documentFieldRetainsNestedFields(field) && field.containsNestedFields !== true)
    const { endBlockId: _pageEndBlockId, ...pageTemplate } = oldPage ?? {}
    const end = runText(block.runs).length
    const pageText = metadata.pageText ?? String(metadata.pageNumber)
    setDocumentTextFields(block, [...documentTextFields(block), pageFieldWithParent({ ...cloneModel(pageTemplate), id: oldPage?.id ?? documentId('field'), field: 'PAGEREF',
      instruction: oldPage?.instruction ?? pageReferenceInstruction(metadata.headingId),
      startOffset: end - pageText.length, endOffset: end, cachedResult: pageText, containsNestedFields: false }, outer.id)])
  }
}

function createTocBlock(
  tocId: string,
  role: DocumentTocMetadata['role'],
  text: string,
  options: DocumentTocOptions,
  details: Pick<DocumentTocMetadata, 'headingId' | 'headingText' | 'numberingPrefix' | 'numberingText' | 'numberingTabContext' | 'titleText' | 'level' | 'pageNumber' | 'pageText' | 'headingParagraphId' | 'headingOffset' | 'sourceFieldId' | 'hidePageNumber'> = {},
  id = documentId('toc'),
): DocumentBlock {
  const block = createParagraph()
  block.id = id
  block.runs = [createRun(text, role === 'title' ? { bold: true, fontSize: options.format === 'modern' ? 18 : 16 } : {})]
  block.style = {
    ...block.style,
    indent: 0,
    indentStart: role === 'entry' ? Math.max(0, (details.level ?? 1) - 1) * (options.format === 'classic' ? 14 : options.format === 'simple' ? 12 : options.format === 'modern' ? 20 : 18) : 0,
    spaceAfter: options.format === 'modern' ? 6 : 2,
    lineHeight: options.format === 'simple' ? 1.2 : 1.35,
  }
  block.metadata[TOC_METADATA_KEY] = {
    id: tocId,
    role,
    ...details,
    options: { ...options },
  } satisfies DocumentTocMetadata
  return block
}

export function collectDocumentTocHeadings(model: DocumentModel, levels: number, minimumLevel = 1, sources?: DocumentTocSources, preserveTabs?: boolean): DocumentTocHeading[] {
  return collectDocumentTocSourceHeadings(model, normalizeTocOptions({ levels, minimumLevel, sources, preserveTabs }))
}

function remapTocEntryRuns(previous: DocumentBlock, text: string, options: DocumentTocOptions, pageText: string | undefined, model: DocumentModel,
  heading?: DocumentTocHeading): DocumentRun[] {
  if (runText(previous.runs) === text) return cloneModel(previous.runs as DocumentRun[])
  const pages = documentTextFields(previous).filter(field => documentTocPageResultField(field) && !field.endBlockId)
  const page = pages.length === 1 ? pages[0] : undefined
  const oldPrefix = tocMetadata(previous)?.numberingPrefix
  if (oldPrefix && runText(previous.runs).startsWith(oldPrefix)) {
    const runs = previous.runs as DocumentRun[], defaults = documentDefaultStyle(model).text
    const source = sliceRuns(runs, oldPrefix.length, page?.startOffset), prefix = heading?.numberingPrefix ?? ''
    const inherited = documentRunStyleAt(source, 0, source[0]?.text.length ?? 0) ?? defaults
    const hasPage = options.showPageNumbers && pageText !== undefined
    const pageStart = hasPage ? text.length - pageText.length : text.length
    const result = [...(prefix ? [createRun(prefix, inherited)] : []),
      ...remapDocumentStoryFieldRuns(source, text.slice(prefix.length, pageStart), defaults)]
    if (!hasPage) return result
    const cached = page ? sliceRuns(runs, page.startOffset, page.endOffset) : []
    return [...result, ...remapDocumentStoryFieldRuns(cached.length ? cached : [createRun('', inherited)], pageText, defaults)]
  }
  if (!page) return remapDocumentStoryFieldRuns(previous.runs as DocumentRun[], text, documentDefaultStyle(model).text)
  const defaults = documentDefaultStyle(model).text, runs = previous.runs as DocumentRun[]
  const prefix = sliceRuns(runs, 0, page.startOffset)
  if (!options.showPageNumbers || pageText === undefined) return remapDocumentStoryFieldRuns(prefix, text, defaults)
  const digits = pageText, start = text.length - digits.length
  const cached = sliceRuns(runs, page.startOffset, page.endOffset)
  const inherited = documentRunStyleAt(runs, page.startOffset, page.endOffset) ?? defaults
  return [...remapDocumentStoryFieldRuns(prefix, text.slice(0, start), defaults),
    ...remapDocumentStoryFieldRuns(cached.length ? cached : [createRun('', inherited)], digits, defaults)]
}

/** Full result regeneration keeps character formatting, while removing old authored atoms. */
function tocFormatTemplate(previous: DocumentBlock): DocumentBlock {
  return { ...previous, runs: previous.runs.map(run => {
    const next = cloneModel(run)
    if (next.metadata) {
      clearDocumentImageAtomStyleMetadata(next.metadata)
      for (const key of ['note', 'noteReference', 'latexFormula', 'univerBodyLatexRangeSource', 'univerBodyLatexConfigSource']) delete next.metadata[key]
    }
    return next
  }) }
}

export function buildDocumentTocBlocks(
  model: DocumentModel,
  options: DocumentTocOptions,
  pageNumbers: DocumentTocPageNumbers = {},
  tocId = documentId('document-toc'),
  existingBlocks: readonly DocumentBlock[] = [],
  titleText = 'Contents',
  includeTitle = true,
  pageLocations: DocumentTocPageLocations = {},
): DocumentBlock[] {
  options = normalizeTocOptions(options)
  const headings = collectDocumentTocHeadings(model, options.levels, options.minimumLevel, options.sources, options.preserveTabs)
  if (!headings.length) return []
  const existingIds = new Map(existingBlocks.flatMap((block) => {
    const metadata = tocMetadata(block)
    return metadata?.role === 'entry' && metadata.headingId ? [[metadata.headingId, block.id] as const] : []
  }))
  const oldTitleBlock = existingBlocks.find((block) => tocMetadata(block)?.role === 'title')
  const noTabHangIndent = documentNoTabHangIndent(model)
  const previousNative = existingBlocks.map(tocMetadata).find(metadata => metadata?.native)?.native
  const hyperlinkFont = previousNative && documentNativeTocHyperlinkFont(model, previousNative.hyperlinks !== false)
  const previousEntries = previousNative ? existingBlocks.filter(old => tocMetadata(old)?.role === 'entry') : []
  const titleBlocks = includeTitle
    ? [createTocBlock(tocId, 'title', titleText, options, { titleText }, oldTitleBlock?.id)]
    : []
  const entries = headings.map((heading) => {
    const previous = existingBlocks.find(old => tocMetadata(old)?.headingId === heading.id)
    const previousOptions = previous && tocMetadata(previous)?.options
    const entryOptions = { ...options, ...(previousOptions ? { tabLeader: previousOptions.tabLeader } : {}) }
    const pageNumber = documentTocShowsPageNumber(entryOptions, heading.level) && !heading.hidePageNumber ? pageNumbers[heading.id] : undefined
    const oldPage = previous && documentTextFields(previous).find(field => documentTocPageResultField(field) && !documentFieldRetainsNestedFields(field))
    const pageText = pageNumber == null ? undefined : documentTocPageReferenceResult(oldPage, pageNumber, tocPageLocation(pageLocations, heading.id, oldPage), oldPage && pageLocations[oldPage.id] || previous && pageLocations[previous.id], documentTocNumberPictureResolver(model, oldPage))
    const block = createTocBlock(tocId, 'entry', displayText(heading, entryOptions, pageText), entryOptions, {
      headingId: heading.id,
      headingText: heading.text,
      ...(heading.numberingPrefix ? { numberingPrefix: heading.numberingPrefix } : {}),
      ...(heading.numberingText ? { numberingText: heading.numberingText } : {}),
      ...(noTabHangIndent || previousNative ? { numberingTabContext: {
        ...(noTabHangIndent ? { noTabHangIndent: true } : {}),
        ...(previousNative ? { resetEntryParagraphFormatting: true } : {}),
      } } : {}),
      level: heading.level,
      ...(heading.paragraphId ? { headingParagraphId: heading.paragraphId, headingOffset: heading.sourceOffset ?? 0 } : {}),
      ...(heading.sourceFieldId ? { sourceFieldId: heading.sourceFieldId } : {}),
      ...(heading.hidePageNumber ? { hidePageNumber: true } : {}),
      ...(pageNumber == null ? {} : { pageNumber, ...(pageText === String(pageNumber) ? {} : { pageText }) }),
    }, existingIds.get(heading.id))
    if (previousNative) (block.metadata[TOC_METADATA_KEY] as DocumentTocMetadata).native = { fieldId: previousNative.fieldId, instruction: previousNative.instruction, hyperlinks: previousNative.hyperlinks }
    return block
  })
  const blocks = [...titleBlocks, ...entries]
  for (const block of blocks) {
    const previous = existingBlocks.find(old => old.id === block.id)
    if (!previous) continue
    const text = runText(block.runs)
    block.metadata = { ...cloneModel(previous.metadata), ...block.metadata }
    block.style = { ...cloneModel(previous.style), ...block.style }
    const template = tocFormatTemplate(previous)
    block.runs = tocMetadata(block)?.role === 'entry' ? remapTocEntryRuns(template, text, tocMetadata(block)!.options!, tocMetadata(block)?.pageNumber == null ? undefined : tocMetadata(block)?.pageText ?? String(tocMetadata(block)!.pageNumber), model,
      headings.find(heading => heading.id === tocMetadata(block)?.headingId))
      : template.runs.length === 1 ? [{ ...template.runs[0]!, text }]
        : remapDocumentStoryFieldRuns(template.runs as DocumentRun[], text, documentDefaultStyle(model).text)
    reconcileDocumentLatexBlockMarker(block)
    if (text !== runText(previous.runs)) delete block.metadata.html
  }
  for (const [index, block] of entries.entries()) {
    const heading = headings[index]!
    if (previousNative) {
      const previous = existingBlocks.find(old => tocMetadata(old)?.headingId === heading.id)
      const format = documentNativeTocEntryFormat(model, previousEntries, index, heading.level, previous, tocMetadata(block)!.options!, !!heading.numberingText)
      block.style = format.style
      const text = runText(block.runs)
      block.runs = hyperlinkFont && Object.keys(hyperlinkFont).length
        ? [createRun(text.slice(0, heading.text.length), { ...format.text, ...hyperlinkFont }),
          ...(text.length > heading.text.length ? [createRun(text.slice(heading.text.length), format.text)] : [])]
        : [createRun(text, format.text)]
      const metadata = tocMetadata(block)!
      metadata.numberingTabContext = { ...metadata.numberingTabContext, paragraphStyleId: format.styleId, resolvedParagraphFormatting: true }
      const source = block.metadata.source && typeof block.metadata.source === 'object' && !Array.isArray(block.metadata.source)
        ? block.metadata.source as Record<string, unknown> : {}
      const details = source.details && typeof source.details === 'object' && !Array.isArray(source.details) ? source.details as Record<string, unknown> : {}
      block.metadata.source = { ...source, details: { ...details, styleId: format.styleId, style: format.nativeStyle } }
      block.metadata.style = format.nativeStyle
      block.metadata.paragraphStyleId = format.styleId
      // These describe the former cache's direct paragraph formatting. Named
      // border/mark projections still require their independent native adapter.
      delete block.metadata.documentParagraphBorderSource
      delete block.metadata.univerBodyParagraphMarkTextStyle
      // Spacing commands must read the new named style rather than the former
      // cache paragraph's direct-format baseline.
      block.metadata.officeParagraphSpacingSource = { version: 1, styleId: format.styleId, inherited: {
        spaceBeforePx: format.style.spaceBefore, spaceAfterPx: format.style.spaceAfter,
        ...(format.style.beforeAutoSpacing === undefined ? {} : { beforeAutoSpacing: format.style.beforeAutoSpacing }),
        ...(format.style.afterAutoSpacing === undefined ? {} : { afterAutoSpacing: format.style.afterAutoSpacing }),
        ...(format.style.contextualSpacing === undefined ? {} : { contextualSpacing: format.style.contextualSpacing }),
      } }
    }
    // The resolved marker is already ordinary TOC text; retaining the source
    // list would draw/count it a second time on Canvas or native reopening.
    clearBlockNumbering(block)
    if (heading.numberingPrefix && heading.numberingStyle && Object.keys(heading.numberingStyle).length) {
      const end = heading.numberingPrefix.length - 1
      block.runs = [...sliceRuns(block.runs, 0, end).map(run => ({ ...run, ...heading.numberingStyle })), ...sliceRuns(block.runs, end)]
    }
    // Native formatting recreates runs even when the page and title are unchanged.
    // Keep their identities so an identical layout pass can settle.
    if (previousNative) {
      const previous = existingBlocks.find(old => old.id === block.id)
      if (previous) block.runs.forEach((run, i) => {
        const before = previous.runs[i]
        if (before && before.text === run.text) run.id = before.id
      })
    }
  }
  installDocumentTocFields(blocks, options, existingBlocks)
  return blocks
}

export function updateDocumentToc(
  model: DocumentModel,
  tocId: string,
  mode: DocumentTocUpdateMode,
  pageNumbers: DocumentTocPageNumbers = {},
  pageLocations: DocumentTocPageLocations = {},
): boolean {
  const tocBlocks = documentTocBlocks(model, tocId)
  if (!tocBlocks.length) return false

  if (mode === 'pageNumbersOnly') {
    const plan = prepareDocumentTocPageNumberUpdate(model, tocId, pageNumbers, undefined, undefined, pageLocations)
    if (!plan) return false
    applyDocumentTocPageNumberUpdate(model, plan)
    return true
  }

  const plan = prepareDocumentTocFullUpdate(model, tocId, pageNumbers, undefined, undefined, pageLocations)
  if (!plan) return false
  applyDocumentTocMutation(model, plan)
  return true
}

function fieldResultText(range: DocumentTextFieldRange, paragraphs: readonly DocumentTextFieldParagraph[]): string {
  return paragraphs.filter(paragraph => paragraph.absoluteStart >= range.startParagraph.absoluteStart
    && paragraph.absoluteStart <= range.endParagraph.absoluteStart).map(paragraph => paragraph.text.slice(
    paragraph.block.id === range.block.id ? range.field.startOffset : 0,
    paragraph.block.id === range.endParagraph.block.id ? range.field.endOffset : undefined,
  )).join('\n')
}

function tocOuterFields(model: DocumentModel, blocks: readonly DocumentBlock[]): DocumentTextFieldRange[] {
  const paragraphs = documentTextFieldParagraphs(model), ids = new Set(blocks.map(block => block.id))
  return documentTextFieldRanges(model).filter(range => range.field.field.toUpperCase() === 'TOC'
    && paragraphs.some(paragraph => ids.has(paragraph.block.id) && paragraph.absoluteStart >= range.startParagraph.absoluteStart
      && paragraph.absoluteStart <= range.endParagraph.absoluteStart))
}

function tocRetainsPartialNativeResult(blocks: readonly DocumentBlock[], fields: readonly DocumentTextFieldRange[]): boolean {
  const ids = new Set(blocks.map(block => block.id))
  return fields.some(range => ids.has(range.block.id) && range.field.startOffset !== 0
    || ids.has(range.endParagraph.block.id) && range.field.endOffset !== range.endParagraph.text.length)
}

export type DocumentTocAction = DocumentTocUpdateMode | 'delete'

/** Explain the same source constraints used by the detached mutation planners. */
export function documentTocActionUnavailableReason(
  model: DocumentModel, tocId: string, action: DocumentTocAction, pageNumbers: DocumentTocPageNumbers = {},
  pageLocations: DocumentTocPageLocations = {},
): string | undefined {
  if (action !== 'delete') {
    const converted = prepareDocumentTocNativeNestedFields(model, tocId)
    if (converted) { hydrateDocumentTocsFromNativeFields(converted); return documentTocActionUnavailableReason(converted, tocId, action, pageNumbers, pageLocations) }
  }
  const blocks = documentTocBlocks(model, tocId)
  if (!blocks.length) return '目标目录已不存在，请重新选择。'
  if (!supportsDocumentTableOfContents(model)) return '当前文档模式尚未接入正文目录。'
  const outer = tocOuterFields(model, blocks)
  const options = blocks.map(tocMetadata).find(metadata => metadata?.options)?.options
  const survivingHeadings = action === 'all' && options
    ? new Map(collectDocumentTocHeadings(model, options.levels, options.minimumLevel, options.sources, options.preserveTabs).map(heading => [heading.id, heading])) : undefined
  if (outer.some(range => documentFieldLocked(range.field))) return '目录字段已锁定。'
  for (const metadata of blocks.map(tocMetadata)) {
    if (!metadata?.native) continue
    const source = outer.find(range => range.field.id === metadata.native!.fieldId)
    if (!source || source.block.id !== blocks[0]!.id || source.endParagraph.block.id !== blocks.at(-1)!.id) return '原生目录的字段范围已改变，请重新解析目录后再操作。'
    if (action !== 'delete' && metadata.native.instruction !== undefined && metadata.native.instruction !== (source.field.instruction ?? '')) return '原生目录指令已改变，请重新解析选项和标题目标后再更新。'
  }
  if (action !== 'delete' && outer.some(range => documentFieldRetainsNestedFields(range.field))) return '原生目录的相对嵌套字段范围尚未转换，当前不能安全更新。'
  if (action !== 'delete') for (const block of blocks) for (const page of documentTextFields(block)) {
    if (!documentTocPageResultField(page) || documentFieldLocked(page) || !page.instruction?.trim()) continue
    const reference = documentTocPageReference(page), headingId = tocMetadata(block)?.native?.pageHeadingIds?.[page.id] ?? tocMetadata(block)?.headingId
    // Full regeneration removes obsolete source entries and their page fields.
    // A deleted source must not prevent the field's real empty-result update.
    if (survivingHeadings) {
      const heading = headingId && survivingHeadings.get(headingId)
      if (!heading || !documentTocShowsPageNumber(options!, heading.level) || heading.hidePageNumber) continue
    }
    if (reference.reason) return reference.reason
    if (reference.numberPicture !== undefined) {
      try { documentFieldNumberPicture(1, reference.numberPicture, page.language, documentTocNumberPictureResolver(model, page)) }
      catch (error) { return error instanceof Error ? error.message : String(error) }
    }
    if (reference.relative && (!headingId || !tocPageLocation(pageLocations, headingId, page) || !(pageLocations[page.id] ?? pageLocations[block.id]))) return '相对 PAGEREF 需要当前目标和字段的物理分页位置。'
  }
  if (action === 'pageNumbersOnly') return blocks.map(tocMetadata).find(metadata => metadata?.native?.pageUpdateUnavailableReason)?.native?.pageUpdateUnavailableReason
  const ids = new Set(blocks.map(block => block.id)), paragraphs = documentTextFieldParagraphs(model)
  const first = paragraphs.find(paragraph => paragraph.block.id === blocks[0]!.id)
  const last = paragraphs.find(paragraph => paragraph.block.id === blocks.at(-1)!.id)
  if (first && last && documentTextFieldRanges(model).some(range => documentFieldLocked(range.field)
    && (documentTextFieldRangeIntersects(range, first.absoluteStart, last.absoluteEnd) || ids.has(range.block.id)))) return '目录结果中包含锁定字段。'
  if (blocks.some(block => block.metadata.nativeFieldSource !== undefined)) return '原生目录来源尚未映射为可安全重建的字段范围。'
  if (action === 'delete') return undefined
  const nativeReason = blocks.map(tocMetadata).find(metadata => metadata?.native?.fullUpdateUnavailableReason)?.native?.fullUpdateUnavailableReason
  if (nativeReason) return nativeReason
  if (blocks.some(block => { const native = tocMetadata(block)?.native; return native && native.hyperlinks !== false })) {
    try { if (documentTocStyleSource(model)?.unresolved) return '原生目录链接字体来源尚未解析，无法全量更新目录。' }
    catch (error) { return error instanceof Error ? error.message : String(error) }
  }
  if (!options) return '目录选项已缺失，请重新定位目录。'
  const headings = collectDocumentTocHeadings(model, options.levels, options.minimumLevel, options.sources, options.preserveTabs)
  if (headings.some(heading => documentTocShowsPageNumber(options, heading.level) && !heading.hidePageNumber && (!Number.isSafeInteger(pageNumbers[heading.id]) || pageNumbers[heading.id]! < 1))) return '部分标题的布局页码尚未就绪。'
  return undefined
}

/** Rebuild the field result and all generated children in one detached structural candidate. */
export function prepareDocumentTocFullUpdate(
  model: DocumentModel,
  tocId: string,
  pageNumbers: DocumentTocPageNumbers = {},
  selection?: DocumentSelection,
  timestamp = Date.now(),
  pageLocations: DocumentTocPageLocations = {},
): DocumentTocMutationPlan | undefined {
  const converted = prepareDocumentTocNativeNestedFields(model, tocId)
  if (converted) {
    hydrateDocumentTocsFromNativeFields(converted)
    const plan = prepareDocumentTocFullUpdate(converted, tocId, pageNumbers, selection, timestamp, pageLocations)
    return plan && { ...plan, model: documentTocMutationModel(converted, plan), changed: true }
  }
  const blocks = documentTocBlocks(model, tocId)
  if (!blocks.length) return undefined
  if (documentTocActionUnavailableReason(model, tocId, 'all', pageNumbers, pageLocations)) return undefined
  const isolated = isolateDocumentTocResult(model, tocId, selection, timestamp)
  if (isolated) return prepareDocumentTocFullUpdate(isolated.model, tocId, pageNumbers, isolated.selection, timestamp, pageLocations)
  const outerFields = tocOuterFields(model, blocks)
  if (outerFields.some(range => documentFieldLocked(range.field) || documentFieldRetainsNestedFields(range.field))
    || tocRetainsPartialNativeResult(blocks, outerFields) || blocks.some(block => block.metadata.nativeFieldSource !== undefined)) return undefined
  const title = blocks.find(block => tocMetadata(block)?.role === 'title'), titleMetadata = title && tocMetadata(title)
  const options = titleMetadata?.options ?? blocks.map(tocMetadata).find(metadata => metadata?.role === 'entry')?.options
  if (!options) return undefined
  const headings = collectDocumentTocHeadings(model, options.levels, options.minimumLevel, options.sources, options.preserveTabs)
  if (headings.some(heading => documentTocShowsPageNumber(options, heading.level) && !heading.hidePageNumber && (!Number.isSafeInteger(pageNumbers[heading.id]) || pageNumbers[heading.id]! < 1))) return undefined
  const replacement = headings.length ? buildDocumentTocBlocks(model, options, pageNumbers, tocId, blocks, titleMetadata?.titleText ?? 'Contents', Boolean(title), pageLocations)
    : [...(title ? [cloneModel(title)] : []), createTocBlock(tocId, 'entry', outerFields[0]?.field.language?.toLowerCase().startsWith('zh')
      ? '未找到目录项。' : 'No table of contents entries found.', options, {}, blocks.find(block => tocMetadata(block)?.role === 'entry')?.id)]
  if (!headings.length) {
    const native = blocks.map(tocMetadata).find(metadata => metadata?.native)?.native
    for (const block of replacement) {
      const previous = blocks.find(previous => previous.id === block.id)
      if (previous && !tocMetadata(previous)?.headingId && runText(previous.runs) === runText(block.runs)) block.runs = cloneModel(tocFormatTemplate(previous).runs)
      if (native && tocMetadata(block)?.role === 'entry') (block.metadata[TOC_METADATA_KEY] as DocumentTocMetadata).native = {
        fieldId: native.fieldId, instruction: native.instruction, hyperlinks: native.hyperlinks,
      }
    }
    installDocumentTocFields(replacement, options, blocks)
  }
  const plan = prepareDocumentTocBlockMutation(model, blocks, replacement, new Set(outerFields.map(range => range.field.id)), selection, timestamp)
  const candidate = documentTocMutationModel(model, plan)
  if (outerFields.length) {
    const ids = new Set(replacement.map(block => block.id))
    const sourceIds = new Set(blocks.map(block => block.id))
    for (const { block } of documentTextFieldParagraphs(candidate)) if (ids.has(block.id)) setDocumentTextFields(block, documentTextFields(block).filter(field => field.field.toUpperCase() !== 'TOC'))
    const paragraphs = documentTextFieldParagraphs(candidate), byId = new Map(paragraphs.map(paragraph => [paragraph.block.id, paragraph]))
    const entries = documentTocBlocks(candidate, tocId).filter(block => tocMetadata(block)?.role === 'entry')
    const firstEntry = entries[0]!, lastEntry = entries.at(-1)!
    for (const outer of outerFields) {
      const ownerId = sourceIds.has(outer.block.id) ? tocMetadata(outer.block)?.role === 'title' && title ? title.id : firstEntry.id : outer.block.id
      const tailId = sourceIds.has(outer.endParagraph.block.id) ? lastEntry.id : outer.endParagraph.block.id
      const owner = byId.get(ownerId), tail = byId.get(tailId)
      if (!owner || !tail) throw new RangeError('目录重建后的原生外层字段端点不存在。')
      const startOffset = sourceIds.has(outer.block.id) ? 0 : outer.field.startOffset
      const endOffset = sourceIds.has(outer.endParagraph.block.id) ? tail.text.length : outer.field.endOffset
      const { endBlockId: _oldEndBlockId, startNoteReferenceCount: _oldStartRank, endNoteReferenceCount: _oldEndRank, ...field } = outer.field
      const startRank = assertDocumentNoteReferenceBoundaryRank(owner.noteReferences, startOffset)
      const endRank = assertDocumentNoteReferenceBoundaryRank(tail.noteReferences, endOffset)
      const packet = documentFieldInstructionPacket(field.metadata)
      const metadata = packet ? withDocumentFieldInstructionPacket(field.metadata, mapDocumentFieldInstructionPacket(packet,
        () => ({ blockId: ownerId, offset: startOffset, noteReferenceCount: startRank }))) : field.metadata
      setDocumentTextFields(owner.block, [{ ...cloneModel(field), ...(metadata === undefined ? {} : { metadata }), startOffset, endOffset,
        ...(owner.noteReferences.length ? { startNoteReferenceCount: startRank } : {}), ...(tail.noteReferences.length ? { endNoteReferenceCount: endRank } : {}),
        containsNestedFields: options.showPageNumbers, ...(ownerId === tailId ? {} : { endBlockId: tailId }) }, ...documentTextFields(owner.block)])
      const mapped = documentTextFieldRangesForMutation(candidate).find(range => range.field.id === outer.field.id)!
      setDocumentTextFields(owner.block, documentTextFields(owner.block).map(current => current.id === mapped.field.id
        ? { ...current, cachedResult: fieldResultText(mapped, paragraphs) } : current))
    }
  }
  assignGeneratedTocPageParents(candidate, new Set(replacement.flatMap(block => documentTextFields(block)).filter(documentTocPageResultField).map(field => field.id)),
    outerFields.length ? new Set(outerFields.map(range => range.field.id)) : undefined)
  ensureDocumentTocSourceBookmarks(candidate, tocId)
  reconcileDocumentTocFieldParents(model, candidate)
  documentTextFieldRanges(candidate)
  return { ...plan, model: candidate, blocks: candidate.blocks, contentControls: candidate.contentControls, comments: candidate.comments,
    changed: JSON.stringify(candidate) !== JSON.stringify(model) }
}

/** Delete the complete directory while retaining surrounding fields and a resolvable input target. */
export function prepareDocumentTocDeletion(
  model: DocumentModel,
  tocId: string,
  selection?: DocumentSelection,
  timestamp = Date.now(),
): DocumentTocMutationPlan | undefined {
  const blocks = documentTocBlocks(model, tocId)
  if (!blocks.length) return undefined
  if (documentTocActionUnavailableReason(model, tocId, 'delete')) return undefined
  const isolated = isolateDocumentTocResult(model, tocId, selection, timestamp)
  if (isolated) return prepareDocumentTocDeletion(isolated.model, tocId, isolated.selection, timestamp)
  const outerFields = tocOuterFields(model, blocks)
  if (outerFields.some(range => documentFieldLocked(range.field)) || tocRetainsPartialNativeResult(blocks, outerFields)
    || blocks.some(block => block.metadata.nativeFieldSource !== undefined)) return undefined
  return prepareDocumentTocBlockMutation(model, blocks, [], new Set(outerFields.map(range => range.field.id)), selection, timestamp)
}

function mapTocPagePoint(point: DocumentPoint, blockId: string, start: number, end: number, length: number): DocumentPoint {
  if ((point.cellBlockId ?? point.blockId) !== blockId || point.offset <= start) return point
  return { ...point, offset: point.offset >= end ? point.offset + length - (end - start) : start + Math.min(point.offset - start, length) }
}

function tocPageRangeContainsInlineEntity(block: DocumentBlock, start: number, end: number): boolean {
  let offset = 0
  return block.runs.some(run => {
    const from = offset
    offset += run.text.length
    const entity = run.metadata?.note || run.metadata?.noteReference || run.metadata?.latexFormula
    return Boolean(entity && (run.text.length ? from < end && offset > start : from > start && from < end))
  })
}

/** Resolve every page before publishing, preserving native field definitions and ordinary anchors. */
export function prepareDocumentTocPageNumberUpdate(
  model: DocumentModel,
  tocId: string,
  pageNumbers: DocumentTocPageNumbers = {},
  selection?: DocumentSelection,
  timestamp = Date.now(),
  pageLocations: DocumentTocPageLocations = {},
): DocumentTocPageNumberUpdatePlan | undefined {
  const converted = prepareDocumentTocNativeNestedFields(model, tocId)
  if (converted) {
    hydrateDocumentTocsFromNativeFields(converted)
    const plan = prepareDocumentTocPageNumberUpdate(converted, tocId, pageNumbers, selection, timestamp, pageLocations)
    return plan && { ...plan, model: documentTocMutationModel(converted, plan), changed: true }
  }
  if (typeof timestamp !== 'number' || !Number.isFinite(new Date(timestamp).getTime())) throw new TypeError('目录更新时间无效。')
  const tocBlocks = documentTocBlocks(model, tocId)
  if (!tocBlocks.length) return undefined
  if (documentTocActionUnavailableReason(model, tocId, 'pageNumbersOnly', pageNumbers, pageLocations)) return undefined
  if (selection) for (const point of [selection.anchor, selection.focus]) {
    const block = blockAtPoint(model, point)
    if (!block || !isDocumentTextBoundary(runText(block.runs), point.offset)) throw new RangeError('目录更新选区的 UTF-16 位置无效。')
  }
  const paragraphs = documentTextFieldParagraphs(model), ranges = documentTextFieldRanges(model)
  const parents = documentTextFieldTopologyParents(ranges)
  const tocIds = new Set(tocBlocks.map(block => block.id))
  const outerFields = ranges.filter(range => range.field.field.toUpperCase() === 'TOC'
    && paragraphs.some(paragraph => tocIds.has(paragraph.block.id) && paragraph.absoluteStart >= range.startParagraph.absoluteStart
      && paragraph.absoluteStart <= range.endParagraph.absoluteStart))
  if (outerFields.some(range => documentFieldLocked(range.field) || documentFieldRetainsNestedFields(range.field))) return undefined
  const cacheFieldIds = new Set(outerFields.map(range => range.field.id))
  const replacements: Array<{ blockId: string; metadata: DocumentTocMetadata; pageNumber: number; pageText: string; start: number; end: number; text: string; fieldId: string; createField: boolean }> = []
  let updatablePageFields = 0
  for (const block of tocBlocks) {
    const metadata = tocMetadata(block)
    if (metadata?.role !== 'entry') continue
    const pageFields = ranges.filter(range => range.block.id === block.id && documentTocPageResultField(range.field))
    if (metadata.native ? !pageFields.length : metadata.hidePageNumber || !metadata.options || !documentTocShowsPageNumber(metadata.options, metadata.level ?? 1)) continue
    for (const pageField of pageFields.length ? pageFields : [undefined]) {
    if (pageField && (documentFieldLocked(pageField.field) || documentTextFieldRangeContainsNested(pageField, ranges)
      || pageField.endParagraph.block.id !== block.id)) continue
    const headingId = pageField && metadata.native?.pageHeadingIds?.[pageField.field.id] || metadata.headingId
    if (!headingId) { if (metadata.native) return undefined; continue }
    const text = runText(block.runs), separator = metadata.options ? tocSeparator(metadata.options) : '\t'
    const separatorIndex = metadata.pageNumber == null ? -1 : text.lastIndexOf(separator)
    const start = pageField?.field.startOffset ?? (separatorIndex >= 0 ? separatorIndex + separator.length : text.length)
    const end = pageField?.field.endOffset ?? text.length
    if (tocPageRangeContainsInlineEntity(block, start, end)) continue
    const paragraph = paragraphs.find(paragraph => paragraph.block.id === block.id)
    if (!paragraph) throw new TypeError('目录页码必须属于文本段落。')
    const absoluteStart = paragraph.absoluteStart + start, absoluteEnd = paragraph.absoluteStart + end
    const overlapping = ranges.filter(range => documentTextFieldRangeIntersects(range, absoluteStart, absoluteEnd))
    const ancestorIds = new Set<string>()
    let parent = pageField ? parents[ranges.indexOf(pageField)] : undefined
    while (parent !== undefined) {
      ancestorIds.add(ranges[parent]!.field.id)
      parent = parents[parent]
    }
    if (overlapping.some(range => documentFieldLocked(range.field)
      || documentFieldRetainsNestedFields(range.field)
      || range.field.id !== pageField?.field.id && !ancestorIds.has(range.field.id)
        && !(pageField === undefined && range.field.field.toUpperCase() === 'TOC'))) continue
    const targetLocation = tocPageLocation(pageLocations, headingId, pageField?.field)
    const pageNumber = targetLocation?.pageNumber ?? pageNumbers[headingId]
    if (pageNumber == null || !Number.isSafeInteger(pageNumber) || pageNumber < 1) return undefined
    updatablePageFields++
    for (const id of ancestorIds) cacheFieldIds.add(id)
    const pageText = documentTocPageReferenceResult(pageField?.field, pageNumber, targetLocation, pageField && pageLocations[pageField.field.id] || pageLocations[block.id], documentTocNumberPictureResolver(model, pageField?.field)), result = !pageField && separatorIndex < 0 ? `${separator}${pageText}` : pageText
    if (text.slice(start, end) === result && metadata.pageNumber === pageNumber
      && pageField?.field.cachedResult === pageText) continue
    replacements.push({ blockId: block.id, metadata, pageNumber, pageText, start, end, text: result,
      fieldId: pageField?.field.id ?? documentId('field'), createField: !pageField })
    }
  }
  const repairsCache = ranges.some(range => cacheFieldIds.has(range.field.id) && range.field.cachedResult !== fieldResultText(range, paragraphs))
  if (!replacements.length && !repairsCache) return { blocks: model.blocks, changed: false, updatablePageFields, ...(selection ? { selection } : {}) }
  const candidate = cloneModel(model)
  const candidateBlocks = new Map(documentTextFieldParagraphs(candidate).map(paragraph => [paragraph.block.id, paragraph.block]))
  let nextSelection = selection && cloneModel(selection)
  for (const replacement of replacements.sort((left, right) => left.blockId.localeCompare(right.blockId) || right.start - left.start || right.end - left.end)) {
    const block = candidateBlocks.get(replacement.blockId)!
    const textChanged = runText(block.runs).slice(replacement.start, replacement.end) !== replacement.text
    if (textChanged) {
      const appendedOuterEnds = replacement.start === replacement.end ? documentTextFieldRanges(candidate).filter(range => range.field.field.toUpperCase() === 'TOC'
        && range.endParagraph.block.id === block.id && range.field.endOffset === replacement.start) : []
      const runs = block.runs as DocumentRun[], split = splitDocumentRunRange(runs, replacement.start, replacement.end)
      const cache = sliceRuns(runs, replacement.start, replacement.end)
      const inherited = documentRunStyleAt(runs, replacement.start, replacement.end) ?? documentDefaultStyle(candidate).text
      const result = remapDocumentStoryFieldRuns(cache.length ? cache : [createRun('', inherited)], replacement.text, documentDefaultStyle(candidate).text)
      transformContentControlsForBlockEdit(candidate, block.id, replacement.start, replacement.end, replacement.text.length, undefined, true)
      transformDocumentTextFieldsForBlockEdit(block, replacement.start, replacement.end, replacement.text, replacement.fieldId, candidate)
      block.runs = [...split.before, ...result, ...split.after]
      delete block.metadata.html
      for (const outer of appendedOuterEnds) {
        const current = documentTextFieldRanges(candidate).find(range => range.field.id === outer.field.id)!
        setDocumentTextFields(current.block, documentTextFields(current.block).map(field => field.id === outer.field.id ? { ...field,
          startOffset: outer.block.id === block.id && outer.field.startOffset === replacement.start ? replacement.start : field.startOffset,
          endOffset: replacement.start + replacement.text.length } : field))
      }
      transformDocumentCommentAnchorsForTextEdit(candidate, block.id, replacement.start, replacement.end, replacement.text, timestamp)
      if (nextSelection) nextSelection = {
        anchor: mapTocPagePoint(nextSelection.anchor, block.id, replacement.start, replacement.end, replacement.text.length),
        focus: mapTocPagePoint(nextSelection.focus, block.id, replacement.start, replacement.end, replacement.text.length),
      }
    }
    const { pageText: _oldPageText, ...metadata } = replacement.metadata
    block.metadata[TOC_METADATA_KEY] = { ...metadata, pageNumber: replacement.pageNumber,
      ...(replacement.pageText === String(replacement.pageNumber) ? {} : { pageText: replacement.pageText }) }
    if (replacement.createField) setDocumentTextFields(block, [...documentTextFields(block), { id: replacement.fieldId, field: 'PAGEREF',
      instruction: pageReferenceInstruction(replacement.metadata.headingId!), cachedResult: replacement.pageText,
      startOffset: replacement.start + replacement.text.length - replacement.pageText.length,
      endOffset: replacement.start + replacement.text.length }])
    else setDocumentTextFields(block, documentTextFields(block).map(field => field.id === replacement.fieldId
      ? { ...field, cachedResult: replacement.pageText } : field))
  }
  if (!outerFields.length && replacements.length) {
    const entries = documentTocBlocks(candidate, tocId).filter(block => tocMetadata(block)?.role === 'entry')
    const first = entries[0], last = entries.at(-1), options = first && tocMetadata(first)?.options
    if (first && last && options) setDocumentTextFields(first, [{ id: documentId('field'), field: 'TOC', instruction: buildDocumentTocInstruction(options),
      cachedResult: entries.map(block => runText(block.runs)).join('\n'), startOffset: 0, endOffset: runText(last.runs).length,
      ...(first.id === last.id ? {} : { endBlockId: last.id }) }, ...documentTextFields(first)])
  }
  assignGeneratedTocPageParents(candidate, new Set(replacements.filter(replacement => replacement.createField).map(replacement => replacement.fieldId)))
  const currentParagraphs = documentTextFieldParagraphs(candidate)
  for (const range of documentTextFieldRanges(candidate).filter(range => cacheFieldIds.has(range.field.id))) {
    const cachedResult = fieldResultText(range, currentParagraphs)
    if (range.field.cachedResult !== cachedResult) setDocumentTextFields(range.block, documentTextFields(range.block).map(field => field.id === range.field.id
      ? { ...field, cachedResult } : field))
  }
  reconcileDocumentTocFieldParents(model, candidate)
  documentTextFieldRanges(candidate)
  validateDocumentContentControlRanges(candidate)
  return { model: candidate, blocks: candidate.blocks, contentControls: candidate.contentControls, comments: candidate.comments, changed: true, updatablePageFields,
    ...(nextSelection ? { selection: nextSelection } : {}) }
}

/** Apply an already validated plan; unchanged run objects stay intact for cache-only repairs. */
export function applyDocumentTocPageNumberUpdate(model: DocumentModel, plan: DocumentTocPageNumberUpdatePlan): void {
  if (!plan.changed) return
  if (plan.model) { applyDocumentTocMutation(model, plan); return }
  const prepared = new Map(documentTextFieldParagraphs({ blocks: plan.blocks }).map(({ block }) => [block.id, block]))
  for (const { block } of documentTextFieldParagraphs(model)) {
    const next = prepared.get(block.id)!
    if (JSON.stringify(block.runs) !== JSON.stringify(next.runs)) block.runs = next.runs
    if (JSON.stringify(block.metadata) !== JSON.stringify(next.metadata)) block.metadata = next.metadata
  }
  if (JSON.stringify(model.contentControls) !== JSON.stringify(plan.contentControls)) model.contentControls = plan.contentControls
  if (JSON.stringify(model.comments) !== JSON.stringify(plan.comments)) model.comments = plan.comments
}

export function deleteDocumentToc(model: DocumentModel, tocId: string): boolean {
  const plan = prepareDocumentTocDeletion(model, tocId)
  if (!plan) return false
  applyDocumentTocMutation(model, plan)
  return true
}

export function documentTocIdAtBlock(block: DocumentBlock | undefined): string | undefined {
  return block ? tocMetadata(block)?.id : undefined
}

export function documentTocHeadingTarget(model: DocumentModel, block: DocumentBlock | undefined): string | undefined {
  const metadata = block && tocMetadata(block)
  const headingId = metadata?.role === 'entry' && metadata.native?.hyperlinks !== false ? metadata.headingId : undefined
  if (!headingId) return undefined
  const paragraphId = metadata?.headingParagraphId ?? headingId
  return documentTextFieldParagraphs(model).some(({ block: candidate }) => candidate.id === paragraphId) ? paragraphId : undefined
}

export function documentTocHeadingPoint(model: DocumentModel, block: DocumentBlock | undefined): DocumentPoint | undefined {
  const id = documentTocHeadingTarget(model, block), metadata = block && tocMetadata(block)
  if (!id) return undefined
  const target = textTargets(model).find(target => (target.cellBlockId ?? target.blockId) === id), offset = metadata?.headingOffset ?? 0
  const paragraph = target && blockAtPoint(model, target)
  return target && paragraph && isDocumentTextBoundary(runText(paragraph.runs), offset) ? { ...target, offset } : undefined
}

export function documentTocOptionsAtBlock(block: DocumentBlock | undefined): DocumentTocOptions | undefined {
  const options = block && tocMetadata(block)?.options
  return options && normalizeTocOptions(options)
}

export function documentTocIdForSelection(model: DocumentModel, selection: DocumentSelection): string | undefined {
  if (selection.tableSelection) return undefined
  const { start, end } = orderedSelection(model, selection)
  const targets = textTargets(model)
  const first = targets.findIndex((target) => sameTarget(target, start))
  const last = targets.findIndex((target) => sameTarget(target, end))
  if (first < 0 || last < first) return undefined
  const endExclusive = last > first && end.offset === 0 ? last : last + 1
  const selectedBlocks = targets.slice(first, endExclusive).map((target) => blockAtPoint(model, target))
  const tocIds = new Set(selectedBlocks.map(documentTocIdAtBlock))
  if (tocIds.size !== 1 || tocIds.has(undefined)) return undefined
  return [...tocIds][0]
}

/** Resolve section page labels; an unavailable layout must not fabricate physical labels. */
export function documentTocPageNumbers(headings: readonly { id: string; page: number }[], pages?: readonly { pageNumber: number; isParityBlank?: boolean }[], locations?: DocumentTocPageLocations): DocumentTocPageNumbers {
  return { ...Object.fromEntries(headings.flatMap(({ id, page }) => {
    if (!Number.isSafeInteger(page) || page < 0 || !Number.isSafeInteger(page + 1)) return []
    if (pages === undefined) return [[id, page + 1]]
    const layoutPage = pages[page]
    return layoutPage && !layoutPage.isParityBlank && Number.isSafeInteger(layoutPage.pageNumber) && layoutPage.pageNumber > 0
      ? [[id, layoutPage.pageNumber]] : []
  })), ...Object.fromEntries(Object.entries(locations ?? {}).flatMap(([id, location]) =>
    location && Number.isSafeInteger(location.pageIndex) && location.pageIndex >= 0 && Number.isSafeInteger(location.position) && location.position >= 0
      && Number.isSafeInteger(location.pageNumber) && location.pageNumber > 0
      && (pages === undefined || pages[location.pageIndex] && !pages[location.pageIndex]!.isParityBlank && pages[location.pageIndex]!.pageNumber === location.pageNumber)
      ? [[id, location.pageNumber]] : [])) }
}

export function supportsDocumentTableOfContents(model: DocumentModel): boolean {
  const source = model.metadata?.source
  const documentStyle = model.metadata?.documentStyle
  const sourceStyle = source && typeof source === 'object' && !Array.isArray(source)
    ? (source as Record<string, unknown>).documentStyle
    : undefined
  const flavor = model.metadata?.documentFlavor
    ?? (documentStyle && typeof documentStyle === 'object' && !Array.isArray(documentStyle) ? (documentStyle as Record<string, unknown>).documentFlavor : undefined)
    ?? (sourceStyle && typeof sourceStyle === 'object' && !Array.isArray(sourceStyle) ? (sourceStyle as Record<string, unknown>).documentFlavor : undefined)
  return flavor == null || flavor === 0 || flavor === 1 || (typeof flavor === 'string' && flavor.toLowerCase() === 'traditional')
}
