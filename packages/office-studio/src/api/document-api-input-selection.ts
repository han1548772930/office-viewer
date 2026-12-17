import { DocInputKind } from '../domain/document-kinds'
import type { DocumentModel } from '../domain/model'
import type { DocumentCommand } from '../features/document/commands/document-commands'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../features/document/model/document-block-host'
import { cloneDocumentInputLocation, sanitizeDocumentInputSelection, type DocumentInputLocation } from '../features/document/model/document-input-session'
import { textTargets, type DocumentPoint, type DocumentSelection } from '../features/document/model/document-model'
import { isDocumentTextBoundary } from '../features/document/model/document-story'
import { documentStoryDisplayToInputOffset, projectDocumentStoryBlocks, type DocumentStoryBlockProjection } from '../features/document/model/document-story-blocks'
import { documentTextFieldParagraphs } from '../features/document/model/document-text-fields'
import { documentBlockHostSelectionFromLegacyRange, documentModelForBlockHost, documentModelForStoredBlockHost,
  resolveDocumentBlockHost, resolveDocumentStoredBlockHost } from '../features/document/services/document-block-host'
import { mapDocumentPublicRangeSelection, type DocumentPublicRangeDeletePlan } from '../features/document/services/document-public-range-mutation'
import { resolveSectionHeaderFooter } from '../features/document/services/section-header-footer'
import { storyBuffer } from '../features/document/services/story-editor'

const EMPTY_DELETION: DocumentPublicRangeDeletePlan = { textRanges: [], removeBlockIds: [], merges: [], emptyNotes: [] }

function legalOffset(value: string, offset: number): number {
  let at = Math.max(0, Math.min(value.length, Number.isFinite(offset) ? Math.trunc(offset) : 0))
  while (at > 0 && !isDocumentTextBoundary(value, at)) at--
  return at
}

function sourceHost(model: DocumentModel, host?: DocumentAuxiliaryBlockHost, stored = false): DocumentAuxiliaryBlockHost | undefined {
  return host && (stored ? resolveDocumentStoredBlockHost(model, host) : resolveDocumentBlockHost(model, host)).sourceHost
}

function mappedSelection(before: DocumentModel, after: DocumentModel, selection: DocumentSelection, command: DocumentCommand, sameHost: boolean): DocumentSelection {
  if (sameHost && command.id === 'doc.command.replace-public-range' && command.insertion.point) {
    const mapped = mapDocumentPublicRangeSelection(before, after, selection, command.plan, false)
    const insertion = mapDocumentPublicRangeSelection(before, after, { anchor: command.insertion.point, focus: command.insertion.point }, command.plan, false).focus
    const id = insertion.cellBlockId ?? insertion.blockId, parts = command.text.split('\n'), targets = textTargets(after)
    const map = (point: DocumentPoint): DocumentPoint => {
      if ((point.cellBlockId ?? point.blockId) !== id) return point
      let nextId = id, offset = point.offset
      if (!command.paragraphIds.length) { if (offset >= insertion.offset) offset += command.text.length }
      else if (offset < insertion.offset) nextId = command.paragraphIds[0]!
      else offset = parts.at(-1)!.length + offset - insertion.offset
      const target = targets.find(target => (target.cellBlockId ?? target.blockId) === nextId)
      return target ? { ...target, offset } : point
    }
    return sanitizeDocumentInputSelection(after, { anchor: map(mapped.anchor), focus: map(mapped.focus),
      ...(selection.tableSelection ? { tableSelection: { ...selection.tableSelection, range: { ...selection.tableSelection.range } } } : {}) })
  }
  let mapped = sameHost ? mapDocumentPublicRangeSelection(before, after, selection,
    command.id === 'doc.command.delete-public-range' || command.id === 'doc.command.replace-public-range' ? command.plan : EMPTY_DELETION) : selection
  if (sameHost && command.id === 'doc.command.insert-public-rule' && command.at) {
    const sourceId = command.at.cellBlockId ?? command.at.blockId, at = command.at.offset, targets = textTargets(after)
    const map = (point: DocumentPoint): DocumentPoint => {
      if ((point.cellBlockId ?? point.blockId) !== sourceId) return point
      const id = point.offset < at ? command.paragraphId : sourceId
      const target = targets.find(target => (target.cellBlockId ?? target.blockId) === id)
      return target ? { ...target, offset: point.offset < at ? point.offset : point.offset - at } : point
    }
    // Apply to the original offsets before the suffix has been clamped.
    mapped = { anchor: map(selection.anchor), focus: map(selection.focus) }
  }
  return sanitizeDocumentInputSelection(after, { ...mapped, ...(selection.tableSelection ? { tableSelection: { ...selection.tableSelection, range: { ...selection.tableSelection.range } } } : {}) })
}

/** Preserve both sides of a zero-width PAGE/DATE result through the legacy
 * one-object bridge; a display offset alone cannot distinguish those sides. */
function fieldBoundary(projection: DocumentStoryBlockProjection, offset: number): { id: string; side: 0 | 1 } | undefined {
  let removed = 0
  for (const range of projection.fields) {
    const position = range.absoluteStart - removed
    if (offset === position || offset === position + 1) return { id: range.field.id, side: offset === position ? 0 : 1 }
    removed += range.absoluteEnd - range.absoluteStart - 1
  }
  return undefined
}

function inputFieldBoundary(projection: DocumentStoryBlockProjection, boundary?: ReturnType<typeof fieldBoundary>): number | undefined {
  if (!boundary) return undefined
  let removed = 0
  for (const range of projection.fields) {
    if (range.field.id === boundary.id) return range.absoluteStart - removed + boundary.side
    removed += range.absoluteEnd - range.absoluteStart - 1
  }
  return undefined
}

/** Map a checked existing input location after a detached API mutation. A
 * deleted or retargeted host invalidates that session instead of moving it into
 * another header/note. No valid input session is created by this helper. */
export function mapDocumentApiInputLocation(before: DocumentModel, after: DocumentModel, location: DocumentInputLocation,
  command: DocumentCommand): DocumentInputLocation | undefined {
  try {
    const editedHost = sourceHost(before, command.host)
    if (location.kind === DocInputKind.Body) {
      const originalHost = sourceHost(before, location.host, location.stored), currentHost = sourceHost(after, location.host, location.stored)
      if (!sameDocumentBlockHost(originalHost, currentHost)) return undefined
      const previous = location.host ? location.stored ? documentModelForStoredBlockHost(before, location.host) : documentModelForBlockHost(before, location.host) : before
      const current = location.host ? location.stored ? documentModelForStoredBlockHost(after, location.host) : documentModelForBlockHost(after, location.host) : after
      if (!textTargets(current).length) return undefined
      return { ...cloneDocumentInputLocation(location), kind: 'body', selection: mappedSelection(previous, current, location.selection, command,
        sameDocumentBlockHost(editedHost, originalHost)) }
    }
    const host: DocumentAuxiliaryBlockHost = { kind: 'story', sectionId: location.range.sectionId, story: location.range.story }
    const previousView = resolveDocumentBlockHost(before, host), currentView = resolveDocumentBlockHost(after, host)
    if (!sameDocumentBlockHost(previousView.sourceHost, currentView.sourceHost)) return undefined
    const previous = documentModelForBlockHost(before, host), current = documentModelForBlockHost(after, host)
    if (!textTargets(current).length) return undefined
    const previousProjection = projectDocumentStoryBlocks(previousView.content), projection = projectDocumentStoryBlocks(currentView.content)
    const oldBuffer = storyBuffer(resolveSectionHeaderFooter(before, location.range.sectionId), location.range.story).value
    const buffer = storyBuffer(resolveSectionHeaderFooter(after, location.range.sectionId), location.range.story).value
    const start = legalOffset(oldBuffer, location.range.start), end = legalOffset(oldBuffer, location.range.end)
    const selection = documentBlockHostSelectionFromLegacyRange(before, host.sectionId, host.story, start, end)
    const mapped = mappedSelection(previous, current, selection, command, sameDocumentBlockHost(editedHost, previousView.sourceHost))
    const paragraphs = documentTextFieldParagraphs(current)
    const inputOffset = (point: DocumentPoint, oldOffset: number, affinity: 'start' | 'end') => {
      const preserved = inputFieldBoundary(projection, fieldBoundary(previousProjection, oldOffset))
      if (preserved !== undefined) return legalOffset(buffer, preserved)
      const paragraph = paragraphs.find(paragraph => paragraph.block.id === (point.cellBlockId ?? point.blockId))
      const absolute = (paragraph?.absoluteStart ?? 0) + point.offset
      return legalOffset(buffer, documentStoryDisplayToInputOffset(projection, absolute, affinity))
    }
    const mappedStart = inputOffset(mapped.anchor, start, 'start'), mappedEnd = inputOffset(mapped.focus, end, start === end ? 'start' : 'end')
    return { kind: 'story', range: { ...location.range, start: Math.min(mappedStart, mappedEnd), end: Math.max(mappedStart, mappedEnd) } }
  } catch (error) {
    if (error instanceof RangeError || error instanceof TypeError) return undefined
    throw error
  }
}
