import type { OfficeStudio } from '../../api/office-studio'
import type { DocumentModel } from '../../domain/model'
import { documentStoredBlockHosts, sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../document/model/document-block-host'
import { collapsedSelection, orderedSelection, runText, runsForTarget, sameTarget, textTargets, type DocumentPoint } from '../document/model/document-model'
import { DOCUMENT_STORY_KEYS, isDocumentTextBoundary, type DocumentStoryKey, type DocumentStoryRange } from '../document/model/document-story'
import { resolveSectionHeaderFooter } from '../document/services/section-header-footer'
import { storyBuffer } from '../document/services/story-editor'
import type { OfficeServerComment, OfficeServerCommentAnchor, OfficeServerCommentRange, SyncPath, SyncPathSegment, SyncRecord, SyncValue } from './office-server-protocol'
import { readSyncValue, syncAuthorId, syncPathPrefix } from './sync-structural-mutations'

export interface OfficeServerThread {
  id: string
  root: OfficeServerComment
  replies: OfficeServerComment[]
}

export function officeServerThreads(comments: readonly OfficeServerComment[]): OfficeServerThread[] {
  const threads = new Map<string, OfficeServerThread>()
  for (const item of comments) {
    if (item.commentId === item.threadId) threads.set(item.threadId, { id: item.threadId, root: item, replies: [] })
  }
  for (const item of comments) {
    if (item.commentId !== item.threadId && !item.deleted) threads.get(item.threadId)?.replies.push(item)
  }
  const chronological = (a: OfficeServerComment, b: OfficeServerComment) => a.createdAt - b.createdAt || a.commentId.localeCompare(b.commentId)
  return [...threads.values()].filter(thread => !thread.root.deleted || thread.replies.length)
    .map(thread => ({ ...thread, replies: thread.replies.sort(chronological) }))
    .sort((a, b) => chronological(a.root, b.root))
}

const key = (value: string): SyncPathSegment => ({ kind: 'key', value })
const byId = (value: string): SyncPathSegment => ({ kind: 'id', value })
const bodyPath = [key('blocks')]
const ownerFields = new Set(['runs', 'blocks', 'children', 'table', 'rows', 'cells', 'columns', 'content'])

function ownerPaths(content: SyncRecord, root: SyncPath, ids: ReadonlySet<string>): Map<string, SyncPath | undefined> {
  const matches = new Map<string, SyncPath | undefined>()
  let remaining = 2_000_000
  const pending: Array<{ value: SyncValue | undefined; path: SyncPath }> = [{ value: readSyncValue(content, root), path: root }]
  while (pending.length) {
    const item = pending.pop()!
    if (!item.value || typeof item.value !== 'object') continue
    if (--remaining < 0 || item.path.length > 126) return new Map()
    if (Array.isArray(item.value)) {
      for (const author of item.value) {
        const id = syncAuthorId(author)
        if (id) pending.push({ value: author, path: [...item.path, byId(id)] })
      }
    } else {
      const id = syncAuthorId(item.value)
      if (id && ids.has(id)) matches.set(id, matches.has(id) ? undefined : item.path)
      for (const [field, child] of Object.entries(item.value)) {
        if (ownerFields.has(field)) pending.push({ value: child, path: [...item.path, key(field)] })
        if (field === 'metadata' && child && typeof child === 'object' && !Array.isArray(child) && child.table) {
          pending.push({ value: child.table, path: [...item.path, key('metadata'), key('table')] })
        }
      }
    }
  }
  return matches
}

function hostPath(host?: DocumentAuxiliaryBlockHost): SyncPath | undefined {
  if (!host) return bodyPath
  if (host.kind === 'story') return [key('sectionHeaderFooters'), key(host.sectionId), key('storyContent'), key(host.story), key('blocks')]
  if (host.kind === 'note') return [key(host.noteKind === 'footnote' ? 'footnotes' : 'endnotes'), key(host.noteId), key('content'), key('blocks')]
  return host.dormantIndex === undefined ? [key('noteSettings'), key(host.noteKind), key(host.decoration), key('blocks')] : undefined
}

function validTextRange(text: string, start: number, end: number): boolean {
  return Number.isSafeInteger(start) && Number.isSafeInteger(end) && start >= 0 && end >= start && end <= text.length
    && isDocumentTextBoundary(text, start) && isDocumentTextBoundary(text, end)
}

function usableSheetCoordinate(row: number, column: number): boolean {
  return Number.isInteger(row) && row >= 0 && row < 1_048_576 && Number.isInteger(column) && column >= 0 && column < 16_384
}

function storedStoryBuffer(model: DocumentModel, sectionId: string, story: DocumentStoryKey) {
  const stored = model.sectionHeaderFooters?.[sectionId]
  if (!stored || sectionId !== 'first' && (stored.storyLinkToPrevious?.[story] ?? stored.linkToPrevious)) return undefined
  const section = resolveSectionHeaderFooter(model, sectionId)
  if (stored[story] !== section[story]) return undefined
  return { literal: stored[story], buffer: storyBuffer(section, story) }
}

function captureStoryAnchor(model: DocumentModel, range: DocumentStoryRange): OfficeServerCommentAnchor | undefined {
  const current = storedStoryBuffer(model, range.sectionId, range.story)
  if (!current || !validTextRange(current.buffer.value, range.start, range.end)) return undefined
  const start = current.buffer.literalOffsets[range.start], end = current.buffer.literalOffsets[range.end]
  if (start === undefined || end === undefined) return undefined
  return { path: [key('sectionHeaderFooters'), key(range.sectionId), key(range.story)], start, end }
}

function projectParagraphRanges(model: DocumentModel, content: SyncRecord, root: SyncPath, selection: { anchor: DocumentPoint; focus: DocumentPoint }): OfficeServerCommentAnchor | undefined {
  const { start, end } = orderedSelection(model, selection), targets = textTargets(model)
  const first = targets.findIndex(target => sameTarget(target, start)), last = targets.findIndex(target => sameTarget(target, end))
  if (first < 0 || last < first || last - first >= 256) return undefined
  const selected = targets.slice(first, last + 1)
  const paths = ownerPaths(content, root, new Set(selected.map(target => target.cellBlockId ?? target.blockId)))
  const ranges: OfficeServerCommentRange[] = []
  for (const [index, target] of selected.entries()) {
    const owner = paths.get(target.cellBlockId ?? target.blockId)
    const text = runText(runsForTarget(model, target))
    const from = index === 0 ? start.offset : 0
    const to = index === selected.length - 1 ? end.offset : text.length
    if (!owner || !validTextRange(text, from, to)) return undefined
    ranges.push({ path: [...owner, key('runs')], start: from, end: to })
  }
  const [primary, ...additionalRanges] = ranges
  return primary && { ...primary, ...(additionalRanges.length ? { additionalRanges } : {}) }
}

/** Coordinates belong to the worksheet and text offsets belong to a stable paragraph. */
export function captureOfficeServerCommentAnchor(studio: OfficeStudio, unitId: string): OfficeServerCommentAnchor | undefined {
  const workbook = studio.getWorkbookModel(unitId)
  if (workbook) {
    const selection = studio.getSelection()
    if (selection?.unitId !== unitId || !selection.sheetId || !usableSheetCoordinate(selection.startRow, selection.startColumn)
      || !workbook.sheets.some(sheet => sheet.id === selection.sheetId)) return undefined
    return { path: [key('sheets'), byId(selection.sheetId), key('cells'), key(selection.startRow + ':' + selection.startColumn)] }
  }
  const model = studio.getDocumentModel(unitId), input = studio.getDocumentInputState(unitId)
  if (!model || !input?.valid) return undefined
  if (input.location.kind === 'story') return captureStoryAnchor(model, input.location.range)
  if (input.location.selection.tableSelection) return undefined
  const { host, selection } = input.location
  const root = hostPath(host)
  if (!root) return undefined
  const blocks = host ? documentStoredBlockHosts(model).find(entry => sameDocumentBlockHost(entry.host, host))?.blocks : model.blocks
  if (!blocks) return undefined
  return projectParagraphRanges({ ...model, blocks }, studio.getSynchronizedContent(unitId), root, selection)
}

function matchParagraphRanges(model: DocumentModel, content: SyncRecord, root: SyncPath, ranges: readonly OfficeServerCommentRange[]) {
  const paths = ownerPaths(content, root, new Set(ranges.flatMap(range => {
    const owner = range.path.at(-2)
    return owner?.kind === 'id' ? [owner.value] : []
  })))
  const byOwner = new Map(ranges.map(range => [range.path.at(-2)?.value, range]))
  const points = []
  for (const target of textTargets(model)) {
    const id = target.cellBlockId ?? target.blockId
    const range = byOwner.get(id), path = paths.get(id)
    if (!range || !path || range.path.length !== path.length + 1 || !syncPathPrefix(path, range.path)) continue
    if (!validTextRange(runText(runsForTarget(model, target)), range.start, range.end)) return undefined
    points.push({ start: { ...target, offset: range.start }, end: { ...target, offset: range.end } })
  }
  return points.length === ranges.length ? { anchor: points[0]!.start, focus: points.at(-1)!.end } : undefined
}

export function visitOfficeServerCommentAnchor(studio: OfficeStudio, item: OfficeServerComment): boolean {
  const anchor = item.anchor
  if (!anchor || anchor.orphaned) return false
  const [collection, sheetId, cells, address] = anchor.path
  if (anchor.path.length === 4 && collection?.kind === 'key' && collection.value === 'sheets'
    && sheetId?.kind === 'id' && cells?.kind === 'key' && cells.value === 'cells' && address?.kind === 'key') {
    const indices = /^(\d+):(\d+)$/.exec(address.value)
    if (!indices) return false
    const row = Number(indices[1]), column = Number(indices[2])
    if (!usableSheetCoordinate(row, column) || !studio.getWorkbookModel(item.unitId)?.sheets.some(sheet => sheet.id === sheetId.value)) return false
    studio.setSelection(item.unitId, sheetId.value, { startRow: row, endRow: row, startColumn: column, endColumn: column })
    return true
  }
  if (anchor.start == null || anchor.end == null) return false
  const model = studio.getDocumentModel(item.unitId)
  if (!model) return false
  const canonical = studio.getSynchronizedContent(item.unitId)
  const ranges = [{ path: anchor.path, start: anchor.start, end: anchor.end }, ...(anchor.additionalRanges ?? [])]
  if (ranges.length === 1 && anchor.path.length === 3 && collection?.kind === 'key' && collection.value === 'sectionHeaderFooters'
    && sheetId?.kind === 'key' && cells?.kind === 'key') {
    const story = DOCUMENT_STORY_KEYS.find(story => story === cells.value)
    const current = story && storedStoryBuffer(model, sheetId.value, story)
    const target = textTargets(model)[0]
    if (!story || !current || !target || !validTextRange(current.literal, anchor.start, anchor.end)) return false
    const start = current.buffer.literalOffsets.lastIndexOf(anchor.start)
    const end = anchor.end === anchor.start ? start : current.buffer.literalOffsets.indexOf(anchor.end)
    if (start < 0 || end < start) return false
    studio.setDocumentInputSelection(item.unitId, collapsedSelection({ ...target, offset: 0 }), { sectionId: sheetId.value, story, start, end })
    return true
  }
  if (ranges.every(range => range.path.at(-1)?.value === 'runs')) {
    const root = documentStoredBlockHosts(model).find(entry => {
      const path = hostPath(entry.host)
      return path && syncPathPrefix(path, anchor.path)
    })
    const path = hostPath(root?.host)
    if (!path || !ranges.every(range => syncPathPrefix(path, range.path))) return false
    const selection = matchParagraphRanges(root ? { ...model, blocks: root.blocks } : model, canonical, path, ranges)
    if (!selection) return false
    studio.setDocumentInputSelection(item.unitId, selection, undefined, root?.host, !!root)
    return true
  }
  // Older threads saved exact run IDs. Keep navigating them after an upgrade.
  const owner = anchor.path.at(-2), text = anchor.path.at(-1)
  if (ranges.length !== 1 || !syncPathPrefix(bodyPath, anchor.path) || owner?.kind !== 'id' || text?.kind !== 'key' || text.value !== 'text') return false
  const authorText = readSyncValue(canonical, anchor.path)
  const path = ownerPaths(canonical, bodyPath, new Set([owner.value])).get(owner.value)
  if (typeof authorText !== 'string' || !path || path.length !== anchor.path.length - 1 || !syncPathPrefix(path, anchor.path)
    || !validTextRange(authorText, anchor.start, anchor.end)) return false
  for (const target of textTargets(model)) {
    let offset = 0
    for (const run of runsForTarget(model, target)) {
      if (run.id === owner.value && run.text === authorText) {
        studio.setDocumentInputSelection(item.unitId, {
          anchor: { ...target, offset: offset + anchor.start }, focus: { ...target, offset: offset + anchor.end },
        })
        return true
      }
      offset += run.text.length
    }
  }
  return false
}
