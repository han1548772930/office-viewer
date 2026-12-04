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

/** Detect actual repeated joint states, then retreat one reachable body
 * reference through the existing row/keep/table pager. Reservations are not
 * permanently enlarged, and author reference text/positions remain intact. */
export class DocumentNoteCapacityBacktracking {
  private readonly seen = new Map<string, number>()
  private readonly states: DocumentNoteCapacityState[] = []
  private floorEpoch = ''

  observe(state: DocumentNoteCapacityState, labels: ReadonlyMap<string, DocumentNoteLabel>, floors: ReadonlyMap<string, number>): DocumentNoteCapacityBacktrack | undefined {
    const epoch = JSON.stringify(entries(floors))
    if (epoch !== this.floorEpoch) { this.clear(); this.floorEpoch = epoch }
    const signature = JSON.stringify([entries(state.references), entries(state.reservations).map(([page, height]) => [page, number(height)]),
      [...state.footnoteNotices].sort((a, b) => a - b), [...state.endnoteNotices].sort((a, b) => a - b), entries(state.separators),
      entries(labels).map(([key, label]) => [key, label.label, label.number, label.page, label.recognized])])
    const previous = this.seen.get(signature)
    if (previous === undefined) {
      this.seen.set(signature, this.states.length)
      this.states.push({ references: new Map(state.references), reservations: new Map(state.reservations),
        footnoteNotices: new Set(state.footnoteNotices), endnoteNotices: new Set(state.endnoteNotices), separators: new Map(state.separators) })
      // Dependency progress can permit more passes; cycle history stays bounded
      // independently and never retains complete layout geometry.
      if (this.states.length > 64) this.clear()
      return undefined
    }
    const pressure = new Set<number>(), cycle = [...this.states.slice(previous), state]
    for (const candidate of cycle) {
      for (const page of new Set([...state.reservations.keys(), ...candidate.reservations.keys()]))
        if (Math.abs((state.reservations.get(page) ?? 0) - (candidate.reservations.get(page) ?? 0)) > 1e-6) pressure.add(page)
      for (const [left, right] of [[state.footnoteNotices, candidate.footnoteNotices], [state.endnoteNotices, candidate.endnoteNotices]] as const)
        for (const page of new Set([...left, ...right])) if (left.has(page) !== right.has(page)) pressure.add(page)
      for (const page of new Set([...state.separators.keys(), ...candidate.separators.keys()]))
        if (state.separators.get(page) !== candidate.separators.get(page)) pressure.add(page)
      for (const [key, page] of candidate.references) if (state.references.get(key) !== page) {
        pressure.add(page); const actual = state.references.get(key); if (actual !== undefined) pressure.add(actual)
      }
    }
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

  private clear(): void { this.seen.clear(); this.states.length = 0 }
}
