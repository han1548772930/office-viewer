import { DocHostKind, DocInputKind } from '../../../domain/document-kinds'
import { defineStore } from 'pinia'
import { shallowRef } from 'vue'
import type { DocumentModel } from '../../../domain/model.ts'
import { sameTarget, textTargets, type RunPatch } from '../model/document-model.ts'
import { cloneDocumentInputLocation, cloneDocumentInputMarks, cloneDocumentInputSession, documentInputLocationCollapsed,
  mergeDocumentInputMarks, sameDocumentNoteTableFocus, sameDocumentNoteObjectFocus, sameDocumentInputLocation, sameDocumentInputMarks, sanitizeDocumentInputSelection,
  documentNoteTableEditSession, type DocumentNoteTableEditResult, type DocumentInputLocation, type DocumentInputSession, type DocumentNoteTableFocus, type DocumentNoteObjectFocus } from '../model/document-input-session.ts'
import { rebaseDocumentTableViewSelection } from '../model/document-table-selection.ts'
import { sameDocumentBlockHost } from '../model/document-block-host.ts'
import { documentModelForBlockHost, documentModelForStoredBlockHost } from '../services/document-block-host.ts'
import { normalizeDocumentHeadingSelection } from '../headings/heading-collapse'

/** Typing preferences belong to a document session and never enter its content snapshot or undo stack. */
export const useDocumentInputStore = defineStore('document-input', () => {
  const units = shallowRef<Record<string, DocumentInputSession>>({})
  const noteRenewals = new Map<string, { focus: DocumentNoteObjectFocus | DocumentNoteTableFocus; revision: number; generation: number }>()
  const advances = new Map<string, { location: DocumentInputLocation; modelRevision: number; generation: number; sourceRevision: number; sourceValid: boolean }>()
  const revalidatedSources = new Map<string, { location: DocumentInputLocation; modelRevision: number; generation: number }>()
  const read = (unitId: string) => Object.hasOwn(units.value, unitId) ? units.value[unitId] : undefined
  function get(unitId: string): DocumentInputSession | undefined {
    const state = read(unitId)
    return state ? cloneDocumentInputSession(state) : undefined
  }
  function getMarks(unitId: string, modelRevision: number, location?: DocumentInputLocation): RunPatch {
    const state = read(unitId)
    return state?.valid && state.modelRevision === modelRevision && (!location || sameDocumentInputLocation(state.location, location))
      ? cloneDocumentInputMarks(state.marks) : {}
  }
  function select(unitId: string, location: DocumentInputLocation, modelRevision: number): boolean {
    const previous = read(unitId)
    advances.delete(unitId)
    noteRenewals.delete(unitId)
    revalidatedSources.delete(unitId)
    units.value = { ...units.value, [unitId]: { location: cloneDocumentInputLocation(location), marks: {}, modelRevision,
      generation: (previous?.generation ?? 0) + 1, valid: true } }
    return !previous || !previous.valid || !sameDocumentInputLocation(previous.location, location) || Object.keys(previous.marks).length > 0
  }
  function canSelectNote(unitId: string, modelRevision: number, generation: number): boolean {
    const state = read(unitId)
    return !!state && state.generation === generation && state.modelRevision === modelRevision
      && !!(state.valid || state.noteObject || state.noteTable || state.noteFocusCleared)
  }
  /** A clear during the invalidation/renewal gap must also revoke the pending edit. */
  function clearNoteFocus(unitId: string): boolean {
    const previous = read(unitId)
    if (!previous || previous.valid || !previous.noteObject && !previous.noteTable && !noteRenewals.has(unitId)) return false
    noteRenewals.delete(unitId)
    advances.delete(unitId)
    revalidatedSources.delete(unitId)
    units.value = { ...units.value, [unitId]: { location: cloneDocumentInputLocation(previous.location), marks: {},
      valid: false, noteFocusCleared: true, generation: previous.generation + 1, modelRevision: previous.modelRevision } }
    return true
  }
  /** Caller resolves the live note and checks view access before changing focus. */
  function selectNoteObject(unitId: string, focus: DocumentNoteObjectFocus, modelRevision: number): boolean {
    const previous = read(unitId)
    if (!previous || !canSelectNote(unitId, modelRevision, previous.generation)) return false
    advances.delete(unitId)
    noteRenewals.delete(unitId)
    revalidatedSources.delete(unitId)
    units.value = { ...units.value, [unitId]: { location: cloneDocumentInputLocation(previous.location),
      noteObject: { host: { ...focus.host }, imageId: focus.imageId }, marks: {}, modelRevision,
      generation: previous.generation + 1, valid: false } }
    return true
  }
  /** Table focus has no insertion point. The previous location is only a return address. */
  function selectNoteTable(unitId: string, focus: DocumentNoteTableFocus, modelRevision: number): boolean {
    const previous = read(unitId)
    if (!previous || !canSelectNote(unitId, modelRevision, previous.generation)) return false
    advances.delete(unitId)
    noteRenewals.delete(unitId)
    revalidatedSources.delete(unitId)
    units.value = { ...units.value, [unitId]: cloneDocumentInputSession({ location: previous.location,
      noteTable: focus, marks: {}, modelRevision, generation: previous.generation + 1, valid: false }) }
    return true
  }
  /** Consume the invalidation from one successful object edit. Any intervening
   * selection or focus reset revokes the authorization, even for the same ID. */
  function renewNoteObject(unitId: string, focus: DocumentNoteObjectFocus, modelRevision: number, previousGeneration: number): boolean {
    const previous = read(unitId), ticket = noteRenewals.get(unitId)
    if (!previous || previous.valid || previousGeneration !== previous.generation || previous.modelRevision + 1 !== modelRevision) return false
    const original = previous.noteObject ?? (ticket?.generation === previousGeneration && ticket.revision === previous.modelRevision ? ticket.focus : undefined)
    if (!original || !('imageId' in original) || !sameDocumentNoteObjectFocus(original, focus)) return false
    advances.delete(unitId)
    noteRenewals.delete(unitId)
    revalidatedSources.delete(unitId)
    units.value = { ...units.value, [unitId]: { location: cloneDocumentInputLocation(previous.location), marks: {}, valid: false,
      noteObject: { host: { ...focus.host }, imageId: focus.imageId }, modelRevision, generation: previousGeneration + 1 } }
    return true
  }
  /** Merge and split can change the kind and extent. The original ticket
   * authenticates the old range. The caller resolves the new range against
   * the committed note before renewing this session. */
  function renewNoteTable(unitId: string, previousFocus: DocumentNoteTableFocus, focus: DocumentNoteTableFocus,
    modelRevision: number, previousGeneration: number): boolean {
    if (!sameDocumentBlockHost(previousFocus.host, focus.host) || previousFocus.tableSelection.tableId !== focus.tableSelection.tableId) return false
    return renewNoteTableEdit(unitId, previousFocus, { kind: 'table', tableSelection: focus.tableSelection }, modelRevision, previousGeneration)
  }
  /** Caller has validated the destination against the committed host. A blur or
   * even reselecting the same table while publishing cancels this transition. */
  function renewNoteTableEdit(unitId: string, focus: DocumentNoteTableFocus, result: DocumentNoteTableEditResult,
    modelRevision: number, previousGeneration: number): boolean {
    const previous = read(unitId), ticket = noteRenewals.get(unitId)
    if (!previous || previous.valid || previous.generation !== previousGeneration || previous.modelRevision + 1 !== modelRevision) return false
    const original = previous.noteTable ?? (ticket?.generation === previousGeneration && ticket.revision === previous.modelRevision ? ticket.focus : undefined)
    if (!original || !('tableSelection' in original) || !sameDocumentNoteTableFocus(original, focus)) return false
    const next = documentNoteTableEditSession(previous, original, result, modelRevision)
    advances.delete(unitId)
    noteRenewals.delete(unitId)
    revalidatedSources.delete(unitId)
    units.value = { ...units.value, [unitId]: next }
    return true
  }
  function format(unitId: string, location: DocumentInputLocation, patch: RunPatch, modelRevision: number): boolean {
    if (read(unitId)?.noteFocusCleared || read(unitId)?.noteObject || read(unitId)?.noteTable || noteRenewals.has(unitId)) return false
    if (!documentInputLocationCollapsed(location)) throw new RangeError('待输入格式需要折叠的文字选区。')
    const previous = read(unitId), marks = mergeDocumentInputMarks(getMarks(unitId, modelRevision, location), patch)
    if (previous?.valid && previous.modelRevision === modelRevision && sameDocumentInputLocation(previous.location, location)
      && sameDocumentInputMarks(previous.marks, marks)) return false
    advances.delete(unitId)
    noteRenewals.delete(unitId)
    revalidatedSources.delete(unitId)
    units.value = { ...units.value, [unitId]: { location: cloneDocumentInputLocation(location), marks, modelRevision,
      generation: (previous?.generation ?? 0) + 1, valid: true } }
    return true
  }
  /** Retain a stale draft only for immediate successful-input advancement; readers see no marks. */
  function invalidate(unitId: string): boolean {
    advances.delete(unitId)
    const previous = read(unitId)
    if (previous?.noteTable || previous?.noteObject) {
      noteRenewals.set(unitId, { focus: previous.noteTable ?? previous.noteObject!, revision: previous.modelRevision, generation: previous.generation })
      revalidatedSources.delete(unitId)
      units.value = { ...units.value, [unitId]: { location: previous.location, marks: {}, valid: false,
        generation: previous.generation, modelRevision: previous.modelRevision } }
      return true
    }
    if (previous?.noteFocusCleared) {
      const { noteFocusCleared: _cleared, ...rest } = previous
      units.value = { ...units.value, [unitId]: { ...rest, generation: previous.generation + 1 } }
      return true
    }
    if (!previous?.valid) return false
    units.value = { ...units.value, [unitId]: { ...previous, valid: false } }
    return true
  }
  /** Model replacement keeps surviving structural and continuation targets addressable. */
  function revalidateModel(unitId: string, model: DocumentModel, previousModel?: DocumentModel): boolean {
    const previous = read(unitId)
    if (previous?.noteObject || previous?.noteTable || previous?.noteFocusCleared) return invalidate(unitId)
    if (!previous || previous.location.kind !== DocInputKind.Body) return false
    const host = previous.location.host
    let currentScope = model, previousScope = previousModel
    if (host) {
      try {
        const scoped = previous.location.stored ? documentModelForStoredBlockHost : documentModelForBlockHost
        currentScope = scoped(model, host)
        previousScope = previousModel ? scoped(previousModel, host) : undefined
      } catch (error) {
        if (error instanceof RangeError || error instanceof TypeError) return invalidate(unitId)
        throw error
      }
    }
    // An emptied note/embedded host has no valid caret. Keep the last real
    // coordinates while invalid instead of publishing clampPoint's empty ID.
    if (!currentScope.blocks.length || host?.kind === DocHostKind.Note && !textTargets(currentScope).length) return invalidate(unitId)
    const selection = previous.location.selection
    let view = selection.tableSelection
    if (view && previousScope) {
      try { view = rebaseDocumentTableViewSelection(previousScope, currentScope, view, true) }
      catch (error) { if (error instanceof RangeError || error instanceof TypeError) view = undefined; else throw error }
    }
    const sanitized = sanitizeDocumentInputSelection(currentScope, {
      anchor: { ...selection.anchor }, focus: { ...selection.focus }, ...(view ? { tableSelection: view } : {}),
    })
    const location: DocumentInputLocation = { kind: 'body', ...(host ? { host: { ...host } } : {}), ...(previous.location.stored ? { stored: true as const } : {}),
      selection: host ? sanitized : normalizeDocumentHeadingSelection(currentScope, sanitized) }
    if (sameDocumentInputLocation(previous.location, location)) return false
    const source = revalidatedSources.get(unitId)
    if (!source || source.generation !== previous.generation || source.modelRevision !== previous.modelRevision) revalidatedSources.set(unitId, {
      location: cloneDocumentInputLocation(previous.location), modelRevision: previous.modelRevision, generation: previous.generation,
    })
    advances.delete(unitId)
    units.value = { ...units.value, [unitId]: { ...previous, location, valid: false } }
    return true
  }
  /** Only a checked, committed input may authorize recovery of the stale draft. */
  function allowAdvance(unitId: string, location: DocumentInputLocation, modelRevision: number, generation: number): boolean {
    const previous = read(unitId)
    if (!previous || previous.noteFocusCleared || previous.noteObject || previous.noteTable || noteRenewals.has(unitId) || previous.generation !== generation
      || (previous.valid ? modelRevision !== previous.modelRevision || documentInputLocationCollapsed(previous.location) : modelRevision !== previous.modelRevision + 1)
      || !documentInputLocationCollapsed(location) || previous.location.kind !== location.kind
      || location.kind === DocInputKind.Body && (previous.location.kind !== DocInputKind.Body || previous.location.stored !== location.stored || !sameDocumentBlockHost(previous.location.host, location.host))
      || location.kind === DocInputKind.Story && (previous.location.kind !== DocInputKind.Story || previous.location.range.sectionId !== location.range.sectionId
        || previous.location.range.story !== location.range.story)) return false
    advances.set(unitId, { location: cloneDocumentInputLocation(location), modelRevision, generation,
      sourceRevision: previous.modelRevision, sourceValid: previous.valid })
    return true
  }
  function advance(unitId: string, location: DocumentInputLocation, modelRevision: number): boolean {
    const previous = read(unitId), ticket = advances.get(unitId)
    if (!previous || previous.noteObject || previous.noteTable || !ticket || ticket.modelRevision !== modelRevision || ticket.generation !== previous.generation
      || ticket.sourceRevision !== previous.modelRevision || ticket.sourceValid !== previous.valid
      || modelRevision !== previous.modelRevision + (previous.valid ? 0 : 1) || !sameDocumentInputLocation(ticket.location, location)) return false
    advances.delete(unitId)
    noteRenewals.delete(unitId)
    revalidatedSources.delete(unitId)
    units.value = { ...units.value, [unitId]: { ...previous, location: cloneDocumentInputLocation(location), modelRevision, valid: true,
      marks: cloneDocumentInputMarks(previous.marks), generation: previous.generation + 1 } }
    return true
  }
  /** Body input publishes its new caret and overrides in one reactive assignment. */
  function completeInput(unitId: string, location: DocumentInputLocation, marks: RunPatch, modelRevision: number, generation: number | undefined): boolean {
    const previous = read(unitId)
    if (previous?.noteFocusCleared || previous?.noteObject || previous?.noteTable || noteRenewals.has(unitId) || previous?.generation !== generation || previous && (previous.valid || previous.modelRevision >= modelRevision)
      || !documentInputLocationCollapsed(location)
      || previous?.location.kind === DocInputKind.Body && (location.kind !== DocInputKind.Body || previous.location.stored !== location.stored || !sameDocumentBlockHost(previous.location.host, location.host))) return false
    const preparedMarks = mergeDocumentInputMarks({}, marks)
    advances.delete(unitId)
    noteRenewals.delete(unitId)
    revalidatedSources.delete(unitId)
    units.value = { ...units.value, [unitId]: { location: cloneDocumentInputLocation(location), marks: preparedMarks,
      modelRevision, generation: (generation ?? 0) + 1, valid: true } }
    return true
  }
  /** Restore a checked refresh session, mapping body offsets while retaining typing marks. */
  function completeUnchangedSelection(unitId: string, source: DocumentInputSession, modelRevision: number, location: DocumentInputLocation = source.location,
    allowBodyTargetRelocation = false, allowStoryOffsetRelocation = false): boolean {
    const previous = read(unitId)
    const revalidated = revalidatedSources.get(unitId)
    const sourceLocation = previous && revalidated && revalidated.generation === previous.generation && revalidated.modelRevision === previous.modelRevision
      ? revalidated.location : previous?.location
    if (!source.valid || !previous || previous.noteFocusCleared || previous.noteObject || previous.noteTable || noteRenewals.has(unitId) || previous.valid || modelRevision !== source.modelRevision + 1
      || previous.modelRevision !== source.modelRevision || previous.generation !== source.generation
      || location.kind !== source.location.kind
      || !sourceLocation || !sameDocumentInputLocation(sourceLocation, source.location) || !sameDocumentInputMarks(previous.marks, source.marks)) return false
    if (location.kind === DocInputKind.Story && source.location.kind === DocInputKind.Story && (location.range.sectionId !== source.location.range.sectionId
      || location.range.story !== source.location.range.story || !allowStoryOffsetRelocation && !sameDocumentInputLocation(location, source.location))) return false
    if (location.kind === DocInputKind.Body && source.location.kind === DocInputKind.Body && (location.stored !== source.location.stored || !sameDocumentBlockHost(location.host, source.location.host))) return false
    if (!allowBodyTargetRelocation && location.kind === DocInputKind.Body && source.location.kind === DocInputKind.Body
      && (!sameTarget(location.selection.anchor, source.location.selection.anchor) || !sameTarget(location.selection.focus, source.location.selection.focus))) return false
    advances.delete(unitId)
    noteRenewals.delete(unitId)
    revalidatedSources.delete(unitId)
    units.value = { ...units.value, [unitId]: { ...previous, location: cloneDocumentInputLocation(location),
      marks: cloneDocumentInputMarks(source.marks), modelRevision, valid: true, generation: previous.generation + 1 } }
    return true
  }
  function clearMarks(unitId: string): boolean {
    advances.delete(unitId)
    noteRenewals.delete(unitId)
    revalidatedSources.delete(unitId)
    const previous = read(unitId)
    if (!previous) return false
    if (previous.noteObject || previous.noteTable || previous.noteFocusCleared) {
      units.value = { ...units.value, [unitId]: { location: previous.location, modelRevision: previous.modelRevision,
        valid: false, marks: {}, generation: previous.generation + 1 } }
      return true
    }
    const changed = Object.keys(previous.marks).length > 0
    units.value = { ...units.value, [unitId]: { ...previous, marks: {}, valid: false, generation: previous.generation + 1 } }
    return changed
  }
  function removeUnit(unitId: string): void {
    advances.delete(unitId)
    noteRenewals.delete(unitId)
    revalidatedSources.delete(unitId)
    if (!Object.hasOwn(units.value, unitId)) return
    const next = { ...units.value }; delete next[unitId]; units.value = next
  }
  function clear(): void { noteRenewals.clear(); advances.clear(); revalidatedSources.clear(); units.value = {} }
  return { units, get, getMarks, select, canSelectNote, clearNoteFocus, selectNoteObject, selectNoteTable, renewNoteObject, renewNoteTable, renewNoteTableEdit, format, invalidate, revalidateModel, allowAdvance, advance, completeInput, completeUnchangedSelection, clearMarks, removeUnit, clear }
})
