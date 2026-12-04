import type { DocumentNoteLabel } from '../notes/document-note-numbering'

export interface DocumentNoteCapacityState {
  references: ReadonlyMap<string, number>
  reservations: ReadonlyMap<number, number>
  footnoteNotices: ReadonlySet<number>
  endnoteNotices: ReadonlySet<number>
  separators: ReadonlyMap<number, 'separator' | 'continuationSeparator'>
}
export interface DocumentNoteCapacityBacktrack { runId: string; page: number; noteKey: string }

const number = (value: number) => {
  if (!Number.isFinite(value) || value < 0) throw new RangeError('注释容量状态必须为非负有限值。')
  return Math.round(value * 1e6) / 1e6
}
const entries = <K extends string | number, V>(map: ReadonlyMap<K, V>) => [...map].sort(([left], [right]) =>
  typeof left === 'number' && typeof right === 'number' ? left - right : String(left).localeCompare(String(right)))

function pressureBetween(left: DocumentNoteCapacityState, right: DocumentNoteCapacityState, pressure: Set<number>): void {
  for (const page of new Set([...left.reservations.keys(), ...right.reservations.keys()]))
    if (Math.abs((left.reservations.get(page) ?? 0) - (right.reservations.get(page) ?? 0)) > 1e-6) pressure.add(page)
  for (const [a, b] of [[left.footnoteNotices, right.footnoteNotices], [left.endnoteNotices, right.endnoteNotices]] as const)
    for (const page of new Set([...a, ...b])) if (a.has(page) !== b.has(page)) pressure.add(page)
  for (const page of new Set([...left.separators.keys(), ...right.separators.keys()]))
    if (left.separators.get(page) !== right.separators.get(page)) pressure.add(page)
  for (const key of new Set([...left.references.keys(), ...right.references.keys()])) {
    const a = left.references.get(key), b = right.references.get(key)
    if (a !== b) { if (a !== undefined) pressure.add(a); if (b !== undefined) pressure.add(b) }
  }
}

const snapshot = (state: DocumentNoteCapacityState): DocumentNoteCapacityState => ({ references: new Map(state.references),
  reservations: new Map(state.reservations), footnoteNotices: new Set(state.footnoteNotices),
  endnoteNotices: new Set(state.endnoteNotices), separators: new Map(state.separators) })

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

  observe(state: DocumentNoteCapacityState, labels: ReadonlyMap<string, DocumentNoteLabel>, floors: ReadonlyMap<string, number>): DocumentNoteCapacityBacktrack | undefined {
    const epoch = JSON.stringify(entries(floors))
    if (epoch !== this.floorEpoch) { this.clear(); this.floorEpoch = epoch }
    const signature = JSON.stringify([entries(state.references), entries(state.reservations).map(([page, height]) => [page, number(height)]),
      [...state.footnoteNotices].sort((a, b) => a - b), [...state.endnoteNotices].sort((a, b) => a - b), entries(state.separators),
      entries(labels).map(([key, label]) => [key, label.label, label.number, label.page, label.recognized])])
    const previous = this.seen.get(signature)
    const saved = snapshot(state), longCycle = this.observeLongCycle(signature, saved), pressure = new Set<number>()
    if (previous !== undefined) {
      for (const candidate of this.states) if (candidate.index >= previous) pressureBetween(state, candidate.state, pressure)
    } else {
      const index = this.serial++
      this.seen.set(signature, index); this.states.push({ state: saved, signature, index })
      if (this.states.length > 64) { const oldest = this.states.shift()!; this.seen.delete(oldest.signature) }
    }
    if (longCycle) for (const page of longCycle) pressure.add(page)
    if (!pressure.size) return undefined
    const roots = new Map<string, string>()
    for (const [key] of labels) {
      const page = state.references.get(key)
      if (page === undefined || !pressure.has(page)) continue
      let root = key, label = labels.get(root), visited = new Set<string>()
      while (label?.reference.host?.kind === 'note' && !visited.has(root)) {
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
   * history window, retaining only an anchor, a previous state and the pages
   * that actually changed along this candidate cycle. No layouts are retained. */
  private observeLongCycle(signature: string, state: DocumentNoteCapacityState): ReadonlySet<number> | undefined {
    if (this.anchor === undefined) { this.anchor = signature; this.previous = state; return undefined }
    pressureBetween(this.previous!, state, this.longPressure)
    this.previous = state; this.length++
    if (signature === this.anchor) return new Set(this.longPressure)
    if (this.length === this.power) {
      this.anchor = signature; this.power *= 2; this.length = 0; this.longPressure.clear()
    }
    return undefined
  }

  private clear(): void {
    this.seen.clear(); this.states.length = 0; this.serial = 0
    this.anchor = undefined; this.previous = undefined; this.power = 1; this.length = 0; this.longPressure.clear()
  }
}
