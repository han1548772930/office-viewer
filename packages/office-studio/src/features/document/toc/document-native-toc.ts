import { DocBlockType } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { runText } from '../model/document-model'
import { documentFieldLocked, documentFieldRetainsNestedFields, documentTextFieldParagraphs, documentTextFieldRanges, type DocumentTextFieldRange } from '../model/document-text-fields'
import { documentBookmarkMetadata, documentBookmarkNameKey } from '../model/document-bookmark-anchors'
import { DEFAULT_DOCUMENT_TOC_OPTIONS, documentTocIdAtBlock, type DocumentNativeTocMetadata, type DocumentTocMetadata, type DocumentTocOptions, type DocumentTocTabLeader, type DocumentTocHeading } from './document-toc'
import { documentTocInstructionTokens as instructionTokens, documentTocPageReference } from './document-toc-instructions'
import { collectDocumentTocSourceHeadings, normalizeDocumentTocSources, type DocumentTocSources } from './document-toc-sources'

export interface DocumentNativeTocHydrationEntry {
  fieldId: string
  tocId: string
  blockIds: string[]
  fullUpdateUnavailableReason?: string
  pageUpdateUnavailableReason?: string
}

export interface DocumentNativeTocHydrationReport {
  recognized: DocumentNativeTocHydrationEntry[]
  retained: DocumentNativeTocHydrationEntry[]
  unmapped: Array<{ fieldId: string; reason: string }>
}

function record(value: unknown): Record<string, unknown> {
  return value !== null && typeof value === 'object' && !Array.isArray(value) ? value as Record<string, unknown> : {}
}

function nativeOptions(instruction: string): { options: DocumentTocOptions; hyperlinks: boolean; reason?: string } {
  const options: DocumentTocOptions = { ...DEFAULT_DOCUMENT_TOC_OPTIONS }, tokens = instructionTokens(instruction)
  if (!tokens || tokens[0]?.toUpperCase() !== 'TOC') return { options, hyperlinks: false, reason: '原生目录指令尚未完整解析，不能重建其结果。' }
  let hyperlinks = false, reason: string | undefined, sourceSwitch = false
  const sources: DocumentTocSources = { headings: false, outline: false }
  const parameterSwitches = new Set<string>()
  for (let index = 1; index < tokens.length; index++) {
    const token = tokens[index]!.toLowerCase()
    if (token === '\\h') { hyperlinks = true; continue }
    if (token === '\\u') { sources.outline = true; sourceSwitch = true; continue }
    if (token === '\\w') { options.preserveTabs = true; continue }
    if (token === '\\z') continue
    if (token === '\\f') {
      sourceSwitch = true
      const value = tokens[index + 1]
      // A later \f intentionally supersedes an earlier TC level filter.
      sources.tc = value !== undefined && !value.startsWith('\\') ? { identifier: tokens[++index]! } : {}
      continue
    }
    if (token === '\\n') {
      if (tokens[index + 1] && !tokens[index + 1]!.startsWith('\\')) {
        const value = tokens[++index]!, range = /^(\d+)\s*-\s*(\d+)$/.exec(value)
        const minimum = Number(range?.[1]), maximum = Number(range?.[2])
        if (!range || minimum < 1 || maximum > 9 || maximum < minimum) reason ??= '原生目录隐藏页码的标题级别范围无效。'
        else options.hiddenPageNumberLevels = [...new Set([...(options.hiddenPageNumberLevels ?? []),
          ...Array.from({ length: maximum - minimum + 1 }, (_, offset) => minimum + offset)])].sort((a, b) => a - b)
      } else options.showPageNumbers = false
      continue
    }
    if (token === '\\o' || token === '\\p' || token === '\\t' || token === '\\l') {
      if (parameterSwitches.has(token)) reason ??= '原生目录包含重复的范围或分隔参数，不能推断完整重建结果。'
      parameterSwitches.add(token)
      const value = tokens[index + 1]
      if (value === undefined || value.startsWith('\\')) { reason ??= '原生目录指令缺少参数。'; continue }
      index++
      if (token === '\\p') {
        options.rightAlignPageNumbers = false
        if (value.length > 256 || /[\r\n\u0000]/.test(value)) reason ??= '原生目录页码分隔符无效或超出容量。'
        else options.pageNumberSeparator = value
      } else if (token === '\\t') {
        sourceSwitch = true
        const pairs = value.split(',').map(item => item.trim())
        if (!pairs.length || pairs.length % 2 !== 0) reason ??= '原生目录的自定义样式名称和级别必须成对出现。'
        else {
          const mappings = Array.from({ length: pairs.length / 2 }, (_, offset) => ({ style: pairs[offset * 2]!, level: Number(pairs[offset * 2 + 1]) }))
          try { sources.styleMappings = normalizeDocumentTocSources({ styleMappings: mappings }).styleMappings } catch (error) { reason ??= error instanceof Error ? error.message : String(error) }
        }
      } else {
        const range = /^(\d+)\s*-\s*(\d+)$/.exec(value)
        const minimum = Number(range?.[1]), maximum = Number(range?.[2])
        if (!range || minimum < 1 || maximum > 9 || maximum < minimum) reason ??= '原生目录的条目级别范围无效。'
        else if (token === '\\l') { sourceSwitch = true; sources.tc = { ...sources.tc, minimumLevel: minimum, maximumLevel: maximum } }
        else { sourceSwitch = true; sources.headings = true; options.levels = maximum; if (minimum > 1) options.minimumLevel = minimum }
      }
      continue
    }
    reason ??= '原生目录含有尚未接入完整重建的指令开关或条目来源。'
  }
  // Preserve the ordinary canonical options shape for the common \o + \u.
  if (sourceSwitch && !(sources.headings && sources.outline && !sources.styleMappings && !sources.tc)) options.sources = sources
  if (!options.showPageNumbers) options.rightAlignPageNumbers = false
  return { options, hyperlinks, ...(reason ? { reason } : {}) }
}

function headingTargets(model: DocumentModel, options: DocumentTocOptions): (target: string) => DocumentTocHeading | undefined {
  const paragraphs = documentTextFieldParagraphs(model).map(paragraph => paragraph.block)
  const entries = collectDocumentTocSourceHeadings(model, options), direct = new Map(entries.map(entry => [entry.id, entry]))
  const byParagraph = new Map<string, DocumentTocHeading[]>()
  for (const entry of entries) { const id = entry.paragraphId ?? entry.id, values = byParagraph.get(id) ?? []; values.push(entry); byParagraph.set(id, values) }
  const fallback = (block: DocumentBlock, offset = 0, id = block.id): DocumentTocHeading => ({ id, text: runText(block.runs).replace(/[\r\n\t]/g, ' ').trim(),
    level: block.type === DocBlockType.Heading ? block.level : 1, ...(id !== block.id || offset ? { paragraphId: block.id, sourceOffset: offset } : {}) })
  for (const block of paragraphs) if (!direct.has(block.id)) direct.set(block.id, fallback(block))
  const bookmarks = new Map<string, Array<{ block: DocumentBlock; offset?: number; childIndex?: unknown; entryId?: string }>>()
  const authoritative = new Set<string>()
  for (const bookmark of documentBookmarkMetadata(model.metadata)) {
    if (bookmark.host) continue
    const key = documentBookmarkNameKey(bookmark.name), block = paragraphs.find(block => block.id === bookmark.start.blockId)
    authoritative.add(key)
    const values = bookmarks.get(key) ?? []
    const sourceId = record(bookmark.metadata?.documentTocSource).sourceId
    if (block) values.push({ block, offset: bookmark.start.offset, ...(typeof sourceId === 'string' ? { entryId: sourceId } : {}) })
    bookmarks.set(key, values)
  }
  for (const block of paragraphs) {
    const source = record(block.metadata.source), details = record(source.details)
    for (const value of Array.isArray(details.bookmarks) ? details.bookmarks : []) {
      const bookmark = record(value)
      if (typeof bookmark.name !== 'string' || !bookmark.name) continue
      const key = documentBookmarkNameKey(bookmark.name)
      if (authoritative.has(key)) continue
      const values = bookmarks.get(key) ?? []
      values.push({ block, childIndex: bookmark.childIndex })
      bookmarks.set(key, values)
    }
  }
  return target => {
    const candidates = bookmarks.get(documentBookmarkNameKey(target))
    // A bookmark takes priority over a same-named paragraph ID, as upstream does.
    if (candidates) {
      const candidate = candidates.length === 1 ? candidates[0] : undefined
      if (!candidate || candidate.offset === undefined && candidate.childIndex !== 0) return undefined
      const explicit = candidate.entryId && direct.get(candidate.entryId)
      if (explicit && (explicit.paragraphId ?? explicit.id) === candidate.block.id && (explicit.sourceOffset ?? 0) === (candidate.offset ?? 0)) return explicit
      const offset = candidate.offset ?? 0, matches = (byParagraph.get(candidate.block.id) ?? []).filter(entry => (entry.sourceOffset ?? 0) === offset)
      if (matches.length > 1) return fallback(candidate.block, offset, target)
      return matches[0] ?? fallback(candidate.block, offset, offset ? target : candidate.block.id)
    }
    return direct.get(target)
  }
}

function pageReference(range: DocumentTextFieldRange): { target?: string; reason?: string } {
  return documentTocPageReference(range.field)
}

function linkedHeading(block: DocumentBlock, resolve: (target: string) => DocumentTocHeading | undefined): DocumentTocHeading | undefined {
  const links = [...new Set(block.runs.map(run => run.metadata?.link).filter((link): link is string => typeof link === 'string' && link.startsWith('#')))]
  return links.length === 1 ? resolve(links[0]!.slice(1)) : undefined
}

function nativeLeader(block: DocumentBlock): { leader?: DocumentTocTabLeader; reason?: string } {
  const leaders = new Set<DocumentTocTabLeader>()
    const source = record(block.metadata.source), details = record(source.details), style = record(details.style)
    const tabs = Array.isArray(style.tabStops) ? style.tabStops : []
    for (const value of tabs) {
      const tab = record(value)
      if (tab.alignment !== 'right' || tab.leader === undefined) continue
      const leader = tab.leader === 'none' ? 'none' : tab.leader === 'dot' ? 'dots'
        : tab.leader === 'hyphen' ? 'dashes' : tab.leader === 'underscore' ? 'underline' : undefined
      if (!leader) return { reason: '原生目录的制表位前导符尚未接入完整重建。' }
      leaders.add(leader)
    }
  return { ...(leaders.size ? { leader: [...leaders][0] } : {}) }
}

/**
 * Called after native body field ranges and heading/bookmark provenance exist.
 * This derives context metadata only: text, fields, source XML, dirty state and
 * history are unchanged. Partial/native instruction-only ranges stay preserved
 * in the report; no headings are inferred by comparing displayed strings.
 */
export function hydrateDocumentTocsFromNativeFields(model: DocumentModel): DocumentNativeTocHydrationReport {
  const report: DocumentNativeTocHydrationReport = { recognized: [], retained: [], unmapped: [] }
  const paragraphs = documentTextFieldParagraphs(model), ranges = documentTextFieldRanges(model)
  const outers = ranges.filter(range => range.field.field.toUpperCase() === 'TOC')
  for (const outer of outers) {
    const reject = (reason: string) => { report.unmapped.push({ fieldId: outer.field.id, reason }) }
    const start = outer.startParagraph, tail = outer.endParagraph
    if (record(outer.field.metadata?.source).nestedInInstruction === true) { reject('TOC 位于其他字段指令中，尚未映射为正文目录。'); continue }
    const span = paragraphs.filter(paragraph => paragraph.absoluteStart >= start.absoluteStart && paragraph.absoluteStart <= tail.absoluteStart)
    const blocks = span.map(paragraph => paragraph.block)
    if (!blocks.length) { reject('原生 TOC 结果没有可定位的正文段落。'); continue }
    if (outers.some(other => other.field.id !== outer.field.id && (other.absoluteStart < outer.absoluteEnd && outer.absoluteStart < other.absoluteEnd
      || other.absoluteStart === other.absoluteEnd && other.absoluteStart === outer.absoluteStart && outer.absoluteStart === outer.absoluteEnd))) {
      reject('原生 TOC 与另一个 TOC 结果重叠，不能分配唯一目录上下文。'); continue
    }
    const existingIds = new Set(blocks.map(documentTocIdAtBlock)), existingId = documentTocIdAtBlock(blocks[0])
    const native = blocks.every(block => record(record(block.metadata.documentToc).native).fieldId === outer.field.id)
    if ([...existingIds].some(id => id !== undefined)) {
      if (existingIds.size !== 1 || !existingId) { reject('原生 TOC 与已有目录元数据只部分重叠，保留原状态等待协调。'); continue }
      if (!native) { report.retained.push({ fieldId: outer.field.id, tocId: existingId, blockIds: blocks.map(block => block.id) }); continue }
    }
    const parsed = nativeOptions(outer.field.instruction ?? ''), resolve = headingTargets(model, parsed.options), tocId = existingId ?? outer.field.id
    const currentSourceIds = new Set(collectDocumentTocSourceHeadings(model, parsed.options).map(heading => heading.id))
    const pages = ranges.filter(range => range.field.field.toUpperCase() === 'PAGEREF' && record(range.field.metadata?.source).nestedInInstruction !== true
      && range.absoluteStart >= outer.absoluteStart && range.absoluteEnd <= outer.absoluteEnd)
    let fullReason = parsed.reason, pageReason: string | undefined
    if (documentFieldRetainsNestedFields(outer.field)) fullReason ??= '原生目录的相对嵌套字段范围尚未转换。'
    const metadata: DocumentTocMetadata[] = []
    for (const block of blocks) {
      const leader = nativeLeader(block), options = { ...parsed.options, ...(leader.leader ? { tabLeader: leader.leader } : {}) }
      fullReason ??= leader.reason
      const outsideResult = (heading: DocumentTocHeading) => !blocks.some(block => block.id === (heading.paragraphId ?? heading.id))
      const localPages = pages.filter(range => range.block.id === block.id)
      const page = localPages[0], reference = page && pageReference(page)
      const pageHeadingIds: Record<string, string> = {}
      for (const item of localPages) {
        const target = pageReference(item), heading = target.target && resolve(target.target)
        if (heading && outsideResult(heading)) pageHeadingIds[item.field.id] = heading.id
      }
      const linked = linkedHeading(block, resolve), target = reference?.target && resolve(reference.target)
      const heading = target && outsideResult(target) ? target : !localPages.length && linked && outsideResult(linked) ? linked : undefined
      let rowPageReason: string | undefined
      for (const item of localPages.filter(range => !documentFieldLocked(range.field))) {
        if (item.endParagraph.block.id !== block.id) rowPageReason ??= '原生目录的跨段 PAGEREF 结果不能按单行更新。'
        else rowPageReason ??= pageReference(item).reason ?? (!pageHeadingIds[item.field.id] ? '原生目录的 PAGEREF 尚未关联到唯一的正文来源书签（段首标题书签或显式 TC 位置）。' : undefined)
      }
      pageReason ??= rowPageReason
      // Only a previously resolved source that has left the current selector
      // proves an obsolete entry. Matching result text cannot prove a missing,
      // duplicate or non-start bookmark on the first native hydration.
      const previous = record(block.metadata.documentToc), previousNative = record(previous.native)
      const previousPageIds = record(previousNative.pageHeadingIds)
      for (const item of localPages) {
        const previousId = previousPageIds[item.field.id] ?? (item === page ? previous.headingId : undefined)
        const removedSource = previousNative.fieldId === outer.field.id && typeof previousId === 'string' && !currentSourceIds.has(previousId)
        if (removedSource) pageHeadingIds[item.field.id] = previousId
        if (!removedSource) fullReason ??= pageReference(item).reason ?? (!pageHeadingIds[item.field.id] ? rowPageReason
          ?? '原生目录的 PAGEREF 尚未关联到唯一的正文来源书签。' : undefined)
      }
      const text = page ? runText(block.runs).slice(page.field.startOffset, page.field.endOffset) : ''
      const number = /^\d+$/.test(text) && Number.isSafeInteger(Number(text)) && Number(text) > 0 ? Number(text) : undefined
      metadata.push({ id: tocId, role: 'entry', options: { ...options },
        ...(heading ? { headingId: heading.id, headingText: heading.text, level: heading.level,
          ...(heading.numberingPrefix && runText(block.runs).startsWith(heading.numberingPrefix) ? { numberingPrefix: heading.numberingPrefix,
            ...(heading.numberingText ? { numberingText: heading.numberingText } : {}) } : {}),
          ...(heading.paragraphId ? { headingParagraphId: heading.paragraphId, headingOffset: heading.sourceOffset ?? 0 } : {}),
          ...(heading.sourceFieldId ? { sourceFieldId: heading.sourceFieldId } : {}), ...(heading.hidePageNumber ? { hidePageNumber: true } : {}) } : {}),
        ...(number !== undefined ? { pageNumber: number } : {}),
        ...(page && number === undefined ? { pageText: text } : {}),
        native: { fieldId: outer.field.id, instruction: outer.field.instruction ?? '', hyperlinks: parsed.hyperlinks || linked !== undefined,
          ...(localPages.length > 1 || Object.values(pageHeadingIds).some(id => !currentSourceIds.has(id)) ? { pageHeadingIds } : {}) } })
    }
    const provenance: Omit<DocumentNativeTocMetadata, 'hyperlinks'> = { fieldId: outer.field.id,
      ...(fullReason ? { fullUpdateUnavailableReason: fullReason } : {}), ...(pageReason ? { pageUpdateUnavailableReason: pageReason } : {}) }
    for (const [index, block] of blocks.entries()) {
      const next = metadata[index]!
      next.native = { ...next.native!, ...provenance }
      if (JSON.stringify(block.metadata.documentToc) !== JSON.stringify(next)) block.metadata = { ...block.metadata, documentToc: next }
    }
    report.recognized.push({ fieldId: outer.field.id, tocId, blockIds: blocks.map(block => block.id),
      ...(fullReason ? { fullUpdateUnavailableReason: fullReason } : {}), ...(pageReason ? { pageUpdateUnavailableReason: pageReason } : {}) })
  }
  return report
}
