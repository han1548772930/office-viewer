import { DocInputKind } from '../../../domain/document-kinds'
import { cloneModel } from '../../../domain/serialization.ts'
import type { DocumentModel } from '../../../domain/model.ts'
import { clampPoint, sameTarget, selectionCollapsed, type DocumentSelection, type DocumentTableViewSelection, type RunPatch } from './document-model.ts'
import type { DocumentStoryRange } from './document-story.ts'
import { validateDocumentRunPatch } from './document-run-range.ts'
import { cloneDocumentSelection, createDocumentTableViewSelection, resolveDocumentTableViewSelection, sameDocumentTableViewSelection } from './document-table-selection.ts'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from './document-block-host.ts'

export const SET_DOCUMENT_INPUT_SELECTION_OPERATION = 'doc.operation.set-input-selection'
export const CLEAR_DOCUMENT_INPUT_MARKS_OPERATION = 'doc.operation.clear-input-marks'
export const ADVANCE_DOCUMENT_INPUT_MARKS_OPERATION = 'doc.operation.advance-input-marks'

export const SET_DOCUMENT_NOTE_OBJECT_FOCUS_OPERATION = 'doc.operation.set-note-object-focus'
export interface DocumentNoteObjectFocus {
  host: Extract<DocumentAuxiliaryBlockHost, { kind: 'note' }>
  imageId: string
}

export function sameDocumentNoteObjectFocus(left?: DocumentNoteObjectFocus, right?: DocumentNoteObjectFocus): boolean {
  return !!left && !!right && left.imageId === right.imageId && sameDocumentBlockHost(left.host, right.host)
}

export const SET_DOCUMENT_NOTE_TABLE_FOCUS_OPERATION = 'doc.operation.set-note-table-focus'
export interface DocumentNoteTableFocus {
  host: DocumentNoteObjectFocus['host']
  tableSelection: DocumentTableViewSelection
}
export function sameDocumentNoteTableFocus(left?: DocumentNoteTableFocus, right?: DocumentNoteTableFocus): boolean {
  return !!left && !!right && sameDocumentBlockHost(left.host, right.host)
    && sameDocumentTableViewSelection(left.tableSelection, right.tableSelection)
}

/** Local post-edit destination. Only the authenticated source supplies its host. */
export type DocumentNoteTableEditResult =
  | { kind: 'table'; tableSelection: DocumentTableViewSelection }
  | { kind: 'text'; selection: DocumentSelection }
  | { kind: 'image'; imageId: string }
  | { kind: 'clear' }

/** Publish one focus transition without exposing an intermediate text session. */
export function documentNoteTableEditSession(previous: DocumentInputSession, focus: DocumentNoteTableFocus,
  result: DocumentNoteTableEditResult, modelRevision: number): DocumentInputSession {
  const state = { marks: {}, modelRevision, generation: previous.generation + 1 }
  if (result.kind === 'text') return { ...state, valid: true, location: documentInputLocation(result.selection, undefined, focus.host) }
  const inactive = { ...state, location: cloneDocumentInputLocation(previous.location), valid: false }
  switch (result.kind) {
    case 'table': return { ...inactive, noteTable: { host: { ...focus.host }, tableSelection: cloneModel(result.tableSelection) } }
    case 'image': return { ...inactive, noteObject: { host: { ...focus.host }, imageId: result.imageId } }
    case 'clear': return { ...inactive, noteFocusCleared: true }
    default: throw new TypeError('注释表格编辑后的焦点无效。')
  }
}

export type DocumentInputLocation = { kind: typeof DocInputKind.Body; selection: DocumentSelection; host?: DocumentAuxiliaryBlockHost;
  /** Explicit inspection of the real stored owner, including a dormant linked
   * story. This session flag never becomes a persisted block-host address. */
  stored?: true } | { kind: typeof DocInputKind.Story; range: DocumentStoryRange }
export interface DocumentInputSession {
  /** While an object owns focus, valid is false and location is only the previous real text position. */
  noteObject?: DocumentNoteObjectFocus
  noteTable?: DocumentNoteTableFocus
  /** Explicit blur permits a new note target, never text input at the retained location. */
  noteFocusCleared?: true
  location: DocumentInputLocation
  marks: RunPatch
  modelRevision: number
  generation: number
  valid: boolean
}

/** A story input names the source session and its resulting native caret. */
export interface DocumentStoryInputCommit {
  range: DocumentStoryRange
  caret: number
  modelRevision: number
  generation: number
}

export function documentInputLocation(selection: DocumentSelection, story?: DocumentStoryRange, host?: DocumentAuxiliaryBlockHost, stored = false): DocumentInputLocation {
  if (typeof stored !== 'boolean' || stored && (!host || story)) throw new RangeError('存储内容区输入必须使用明确的块内容区地址。')
  if (story && host) throw new RangeError('输入选区不能同时使用旧文字范围和块内容区地址。')
  return story ? { kind: DocInputKind.Story, range: { ...story, start: Math.min(story.start, story.end), end: Math.max(story.start, story.end) } }
    : { kind: DocInputKind.Body, selection: cloneDocumentSelection(selection), ...(host ? { host: { ...host } } : {}), ...(stored ? { stored: true as const } : {}) }
}

export function cloneDocumentInputLocation(location: DocumentInputLocation): DocumentInputLocation {
  return location.kind === DocInputKind.Story ? { kind: DocInputKind.Story, range: { ...location.range } }
    : { kind: DocInputKind.Body, selection: cloneDocumentSelection(location.selection), ...(location.host ? { host: { ...location.host } } : {}), ...(location.stored ? { stored: true as const } : {}) }
}

/** Revalidate a view after model replacement; its text fallbacks never create content. */
export function sanitizeDocumentInputSelection(model: DocumentModel, selection: DocumentSelection, preservePageAffinity = false): DocumentSelection {
  const cleanPoint = (point: DocumentSelection['anchor']) => {
    const { pageAffinity, ...logical } = clampPoint(model, point)
    return preservePageAffinity && pageAffinity !== undefined ? { ...logical, pageAffinity } : logical
  }
  const fallback = { anchor: cleanPoint(selection.anchor), focus: cleanPoint(selection.focus) }
  if (!selection.tableSelection) return fallback
  try {
    const view = resolveDocumentTableViewSelection(model, selection.tableSelection)
    return createDocumentTableViewSelection(model, view.tableId, view.range, view.kind,
      preservePageAffinity ? view.pageAffinity : undefined, fallback)
  } catch (error) {
    if (error instanceof RangeError || error instanceof TypeError) return fallback
    throw error
  }
}

export function documentInputLocationCollapsed(location: DocumentInputLocation): boolean {
  return location.kind === DocInputKind.Story ? location.range.start === location.range.end : !location.selection.tableSelection && selectionCollapsed(location.selection)
}

export function sameDocumentInputLocation(left: DocumentInputLocation, right: DocumentInputLocation): boolean {
  if (left.kind === DocInputKind.Story) return right.kind === DocInputKind.Story && left.range.sectionId === right.range.sectionId && left.range.story === right.range.story
    && left.range.start === right.range.start && left.range.end === right.range.end
  return right.kind === DocInputKind.Body && left.stored === right.stored && sameDocumentBlockHost(left.host, right.host) && sameTarget(left.selection.anchor, right.selection.anchor) && sameTarget(left.selection.focus, right.selection.focus)
    && left.selection.anchor.offset === right.selection.anchor.offset && left.selection.focus.offset === right.selection.focus.offset
    && left.selection.anchor.pageAffinity === right.selection.anchor.pageAffinity && left.selection.focus.pageAffinity === right.selection.focus.pageAffinity
    && left.selection.anchor.bidiAffinity === right.selection.anchor.bidiAffinity && left.selection.focus.bidiAffinity === right.selection.focus.bidiAffinity
    && sameDocumentTableViewSelection(left.selection.tableSelection, right.selection.tableSelection)
}

/** Undefined color/highlight is a deliberate clear; JSON-cloning the patch would lose that intent. */
export function cloneDocumentInputMarks(patch: RunPatch): RunPatch {
  return { ...patch, ...(patch.metadata ? { metadata: cloneModel(patch.metadata) } : {}) }
}

export function mergeDocumentInputMarks(previous: RunPatch, patch: RunPatch): RunPatch {
  validateDocumentRunPatch(patch)
  return cloneDocumentInputMarks({ ...previous, ...patch })
}

export function sameDocumentInputMarks(left: RunPatch, right: RunPatch): boolean {
  return Object.keys(left).sort().join('\0') === Object.keys(right).sort().join('\0') && JSON.stringify(left) === JSON.stringify(right)
}

export function cloneDocumentInputSession(session: DocumentInputSession): DocumentInputSession {
  return { ...session, ...(session.noteTable ? { noteTable: cloneModel(session.noteTable) } : {}),
    ...(session.noteObject ? { noteObject: cloneModel(session.noteObject) } : {}),
    location: cloneDocumentInputLocation(session.location), marks: cloneDocumentInputMarks(session.marks) }
}
