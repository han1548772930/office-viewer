import { DocHostKind } from '../../../domain/document-kinds'
import type { DocumentNoteLabel } from '../notes/document-note-numbering'
import { sameDocumentFootnoteBoundarySet, type DocumentFootnoteBoundaries, type DocumentFootnoteColumnReservations, type DocumentFootnoteColumnDecorationStates } from './document-note-footprint'
import { sameDocumentNoteFrameSet, type DocumentNoteFrameFootprint } from './document-note-geometry'

export interface DocumentNoteCapacityState {
  references: ReadonlyMap<string, number>
  reservations: ReadonlyMap<number, number>
  footnoteNotices: ReadonlySet<number>
  endnoteNotices: ReadonlySet<number>
  separators: ReadonlyMap<number, 'separator' | 'continuationSeparator'>
  /** Source-note occupancy beyond the reference page; absent for legacy callers. */
  notePages?: ReadonlyMap<string, readonly number[]>
  sharedFootnoteBoundaries?: DocumentFootnoteBoundaries
  referenceFrames?: ReadonlyMap<string, string>
  noteFrames?: DocumentNoteFrameFootprint
  columnReservations?: DocumentFootnoteColumnReservations
  columnDecorations?: DocumentFootnoteColumnDecorationStates
}
export interface DocumentNoteCapacityBacktrack { runId: string; page: number; noteKey: string }

const number = (value: number) => {
  if (!Number.isFinite(value) || value < 0) throw new RangeError('注释容量状态必须为非负有限值。')
  return Math.round(value * 1e6) / 1e6
}
const entries = <K extends string | number, V>(map: ReadonlyMap<K, V>) => [...map].sort(([left], [right]) =>
  typeof left === 'number' && typeof right === 'number' ? left - right : String(left).localeCompare(String(right)))

function pressureBetween(left: DocumentNoteCapacityState, right: DocumentNoteCapacityState, pressure: Set<number>, notes: Set<string>): void {
  const changed = new Set<number>()
  for (const page of new Set([...left.reservations.keys(), ...right.reservations.keys()]))
    if (Math.abs((left.reservations.get(page) ?? 0) - (right.reservations.get(page) ?? 0)) > 1e-6) changed.add(page)
  for (const page of new Set([...(left.columnReservations?.keys() ?? []), ...(right.columnReservations?.keys() ?? [])])) {
    const a = left.columnReservations?.get(page), b = right.columnReservations?.get(page)
    if (a?.sectionId !== b?.sectionId || a?.heights.length !== b?.heights.length
      || a?.heights.some((height, index) => Math.abs(height - b!.heights[index]!) > 1e-6)) changed.add(page)
  }
  for (const page of new Set([...(left.columnDecorations?.keys() ?? []), ...(right.columnDecorations?.keys() ?? [])])) {
    const a = left.columnDecorations?.get(page), b = right.columnDecorations?.get(page)
    if (a?.size !== b?.size || a && [...a].some(([index, value]) => {
      const other = b?.get(index); return value.separator !== other?.separator || value.notice !== other?.notice
    })) changed.add(page)
  }
  for (const [a, b] of [[left.footnoteNotices, right.footnoteNotices], [left.endnoteNotices, right.endnoteNotices]] as const)
    for (const page of new Set([...a, ...b])) if (a.has(page) !== b.has(page)) changed.add(page)
  for (const page of new Set([...left.separators.keys(), ...right.separators.keys()]))
    if (left.separators.get(page) !== right.separators.get(page)) changed.add(page)
  for (const page of new Set([...(left.sharedFootnoteBoundaries?.keys() ?? []), ...(right.sharedFootnoteBoundaries?.keys() ?? [])]))
    if (!sameDocumentFootnoteBoundarySet(left.sharedFootnoteBoundaries?.get(page), right.sharedFootnoteBoundaries?.get(page))) changed.add(page)
  for (const key of new Set([...left.references.keys(), ...right.references.keys()])) {
    const a = left.references.get(key), b = right.references.get(key)
    if (a !== b) { if (a !== undefined) changed.add(a); if (b !== undefined) changed.add(b) }
  }
  for (const key of new Set([...(left.referenceFrames?.keys() ?? []), ...(right.referenceFrames?.keys() ?? [])])) {
    if (left.referenceFrames?.get(key) === right.referenceFrames?.get(key)) continue
    const a = left.references.get(key), b = right.references.get(key)
    if (a !== undefined) changed.add(a)
    if (b !== undefined) changed.add(b)
    notes.add(key)
  }
  for (const key of new Set([...(left.noteFrames?.keys() ?? []), ...(right.noteFrames?.keys() ?? [])])) {
    const a = left.noteFrames?.get(key), b = right.noteFrames?.get(key)
    if (sameDocumentNoteFrameSet(a, b)) continue
    for (const frame of [...(a ?? []), ...(b ?? [])]) changed.add(frame.page)
    notes.add(key)
  }
  for (const key of new Set([...(left.notePages?.keys() ?? []), ...(right.notePages?.keys() ?? [])])) {
    const a = new Set(left.notePages?.get(key)), b = new Set(right.notePages?.get(key))
    for (const page of new Set([...a, ...b])) if (a.has(page) !== b.has(page)) { changed.add(page); notes.add(key) }
  }
  // Attribute each changing continuation to its owner in both states. A note
  // may disappear from the repeated state while still causing that cycle.
  for (const state of [left, right]) for (const [key, pages] of state.notePages ?? [])
    if (pages.some(page => changed.has(page))) notes.add(key)
  for (const page of changed) pressure.add(page)
}

const snapshot = (state: DocumentNoteCapacityState): DocumentNoteCapacityState => ({ references: new Map(state.references),
  reservations: new Map(state.reservations), footnoteNotices: new Set(state.footnoteNotices),
  endnoteNotices: new Set(state.endnoteNotices), separators: new Map(state.separators),
  notePages: new Map([...(state.notePages ?? [])].map(([key, pages]) => [key, [...pages]])),
  referenceFrames: new Map(state.referenceFrames), noteFrames: new Map([...(state.noteFrames ?? [])].map(([key, frames]) => [key, frames.map(frame => ({ ...frame }))])),
  columnReservations: new Map([...(state.columnReservations ?? [])].map(([page, value]) => [page, { sectionId: value.sectionId, heights: [...value.heights] }])),
  columnDecorations: new Map([...(state.columnDecorations ?? [])].map(([page, columns]) => [page, new Map([...columns].map(([index, value]) => [index, { ...value }]))])),
  sharedFootnoteBoundaries: new Map([...(state.sharedFootnoteBoundaries ?? [])].map(([page, ids]) => [page, new Set(ids)])) })

/** Detect actual repeated joint states, then retreat one reachable body
 * reference through the existing row/keep/table pager. Reservations are not
 * permanently enlarged, and author reference text/positions remain intact. */
export class DocumentNoteCapacityBacktracking {
  private readonly seen = new Map<string, number>()
  private readonly states: Array<{ state: DocumentNoteCapacityState; signature: string; index: number }> = []
  private floorEpoch = ''
  private serial = 0
  private anchor?: string
  private previous?: DocumentNoteCapacityState
  private power = 1
  private length = 0
  private readonly longPressure = new Set<number>()
  private readonly longNotes = new Set<string>()

  observe(state: DocumentNoteCapacityState, labels: ReadonlyMap<string, DocumentNoteLabel>, floors: ReadonlyMap<string, number>): DocumentNoteCapacityBacktrack | undefined {
    const epoch = JSON.stringify(entries(floors))
    if (epoch !== this.floorEpoch) { this.clear(); this.floorEpoch = epoch }
    const signature = JSON.stringify([entries(state.references), entries(state.reservations).map(([page, height]) => [page, number(height)]),
      [...state.footnoteNotices].sort((a, b) => a - b), [...state.endnoteNotices].sort((a, b) => a - b), entries(state.separators),
      entries<string, readonly number[]>(state.notePages ?? new Map()).map(([key, pages]) => [key, [...new Set(pages)].sort((a, b) => a - b)]),
      entries<number, ReadonlySet<string>>(state.sharedFootnoteBoundaries ?? new Map()).map(([page, ids]) => [page, [...ids].sort()]),
      entries(state.referenceFrames ?? new Map()), entries(state.noteFrames ?? new Map()),
      entries(state.columnReservations ?? new Map()).map(([page, value]) => [page, value.sectionId, value.heights.map(number)]),
      entries(state.columnDecorations ?? new Map()).map(([page, columns]) => [page, entries(columns)]),
      entries(labels).map(([key, label]) => [key, label.label, label.number, label.page, label.recognized])])
    const previous = this.seen.get(signature)
    const saved = snapshot(state), longCycle = this.observeLongCycle(signature, saved), pressure = new Set<number>(), affectedNotes = new Set<string>()
    if (previous !== undefined) {
      for (const candidate of this.states) if (candidate.index >= previous) pressureBetween(state, candidate.state, pressure, affectedNotes)
    } else {
      const index = this.serial++
      this.seen.set(signature, index); this.states.push({ state: saved, signature, index })
      if (this.states.length > 64) { const oldest = this.states.shift()!; this.seen.delete(oldest.signature) }
    }
    if (longCycle) {
      for (const page of this.longPressure) pressure.add(page)
      for (const key of this.longNotes) affectedNotes.add(key)
    }
    if (!pressure.size) return undefined
    const roots = new Map<string, string>()
    for (const [key] of labels) {
      const page = state.references.get(key)
      if (!affectedNotes.has(key) && (page === undefined || !pressure.has(page))) continue
      let root = key, label = labels.get(root), visited = new Set<string>()
      while (label?.reference.host?.kind === DocHostKind.Note && !visited.has(root)) {
        visited.add(root); root = `${label.reference.host.noteKind}:${label.reference.host.noteId}`; label = labels.get(root)
      }
      if (label && !label.reference.host) roots.set(root, label.reference.run.id)
    }
    // Numbering order is source order. Retreat the last responsible reference,
    // preserving all earlier source rows whenever this boundary is feasible.
    for (const [key] of [...labels].reverse()) {
      const runId = roots.get(key), page = state.references.get(key)
      if (!runId || page === undefined || page >= 39_999 || (floors.get(runId) ?? 0) > page) continue
      this.clear()
      return { runId, page: page + 1, noteKey: key }
    }
    return undefined
  }

  /** Brent's exponentially spaced anchor detects cycles longer than the fast
   * history window, retaining only an anchor signature, a previous state and the pages
   * that actually changed along this candidate cycle. No layouts are retained. */
  private observeLongCycle(signature: string, state: DocumentNoteCapacityState): boolean {
    if (this.anchor === undefined) { this.anchor = signature; this.previous = state; return false }
    pressureBetween(this.previous!, state, this.longPressure, this.longNotes)
    this.previous = state; this.length++
    if (signature === this.anchor) return true
    if (this.length === this.power) {
      this.anchor = signature; this.power *= 2; this.length = 0; this.longPressure.clear(); this.longNotes.clear()
    }
    return false
  }

  private clear(): void {
    this.seen.clear(); this.states.length = 0; this.serial = 0
    this.anchor = undefined; this.previous = undefined; this.power = 1; this.length = 0; this.longPressure.clear(); this.longNotes.clear()
  }
}
