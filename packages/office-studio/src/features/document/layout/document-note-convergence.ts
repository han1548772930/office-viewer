import { DocHostKind } from '../../../domain/document-kinds'
import type { DocumentNoteLabel } from '../notes/document-note-numbering'
import type { DocumentNoteCapacityState } from './document-note-capacity'

const BASE_PASSES = 64
const HARD_PASS_LIMIT = 4096
const MAX_DEPENDENCIES = 250_000

interface NoteDependency { key: string; parent?: string }

/** The source graph has one real owner per note. Only body/story roots and
 * their reachable descendants can earn progress; detached/cyclic components
 * must not manufacture a note region or extend the task's lifetime. */
function reachableDependencies(labels: ReadonlyMap<string, DocumentNoteLabel>): NoteDependency[] {
  if (labels.size > MAX_DEPENDENCIES) throw new RangeError('注释依赖超过单次来源预算。')
  const children = new Map<string, string[]>(), queue: NoteDependency[] = []
  for (const [key, label] of labels) {
    if (label.reference.linked) continue
    const host = label.reference.host
    if (host?.kind !== DocHostKind.Note) queue.push({ key })
    else {
      const parent = `${host.noteKind}:${host.noteId}`, siblings = children.get(parent) ?? []
      siblings.push(key); children.set(parent, siblings)
    }
  }
  const seen = new Set<string>()
  for (let index = 0; index < queue.length; index++) {
    const { key } = queue[index]!
    if (seen.has(key)) continue
    seen.add(key)
    for (const child of children.get(key) ?? []) if (!seen.has(child)) queue.push({ key: child, parent: key })
  }
  return queue
}

/** Finite credits replace a blind fixed-pass cutoff. Each reachable source
 * can earn at most one first-arrival and one first-stable-capacity credit.
 * Increasing reference floors/pages, changing reservations, or revisiting a
 * formerly stable state cannot replenish the budget. Only O(notes) state is
 * retained, independently of the number of completed layout passes. */
export class DocumentNoteConvergenceBudget {
  private readonly dependencies: NoteDependency[]
  private readonly arrived = new Set<string>()
  private readonly creditedStable = new Set<string>()
  private previous = new Map<string, string>()
  private credits = 0
  private completed = 0
  private readonly rejectedBoundaries = new Set<string>()
  private readonly sourceBoundaries: ReadonlySet<string>

  constructor(labels: ReadonlyMap<string, DocumentNoteLabel>, boundaries: ReadonlySet<string> = new Set()) {
    this.dependencies = reachableDependencies(labels); this.sourceBoundaries = new Set(boundaries)
  }

  get passes(): number { return this.completed }
  get maximumPasses(): number { return Math.min(HARD_PASS_LIMIT, BASE_PASSES + this.dependencies.length * 2 + this.sourceBoundaries.size) }
  get allowedPasses(): number { return Math.min(this.maximumPasses, BASE_PASSES + this.credits) }
  get stopReason(): 'hard-limit' | 'no-new-dependency-progress' {
    return this.completed >= HARD_PASS_LIMIT ? 'hard-limit' : 'no-new-dependency-progress'
  }

  /** Rejected shared section cuts also consume a pass. A real authored cut
   * earns one credit once; a repeated conflict cannot restart the same loop. */
  rejectSharedBoundaries(boundaries: ReadonlySet<string>): boolean {
    this.completed++
    let progress = false
    for (const id of boundaries) {
      if (!this.sourceBoundaries.has(id)) throw new RangeError('注释分页冲突不属于已知连续分节来源。')
      if (this.rejectedBoundaries.has(id)) continue
      this.rejectedBoundaries.add(id); this.credits++; progress = true
    }
    return progress && this.completed < this.allowedPasses
  }

  completePass(state: DocumentNoteCapacityState, labels: ReadonlyMap<string, DocumentNoteLabel>): boolean {
    this.completed++
    const current = new Map<string, string>(), stable = new Set<string>()
    for (const { key, parent } of this.dependencies) {
      const page = state.references.get(key), label = labels.get(key)
      if (!label || page === undefined || !Number.isSafeInteger(page) || page < 0 || page >= 40_000
        || parent !== undefined && !current.has(parent)) continue
      const occupied = [...new Set([page, ...(state.notePages?.get(key) ?? []), ...(state.noteFrames?.get(key) ?? []).map(frame => frame.page)])].sort((a, b) => a - b)
      if (occupied.some(index => !Number.isSafeInteger(index) || index < 0 || index >= 40_000
        || !Number.isFinite(state.reservations.get(index) ?? 0) || (state.reservations.get(index) ?? 0) < 0)) continue
      if (!this.arrived.has(key)) { this.arrived.add(key); this.credits++ }
      const signature = JSON.stringify([page, label.label, label.number, label.page, label.recognized,
        state.referenceFrames?.get(key), state.noteFrames?.get(key),
        occupied.map(index => [index, Math.round((state.reservations.get(index) ?? 0) * 1e6) / 1e6,
          state.columnReservations?.get(index),
          [...(state.columnDecorations?.get(index) ?? [])].sort(([a], [b]) => a - b),
          state.footnoteNotices.has(index), state.endnoteNotices.has(index), state.separators.get(index)])])
      current.set(key, signature)
      if (signature !== this.previous.get(key) || parent !== undefined && !stable.has(parent)) continue
      stable.add(key)
      if (!this.creditedStable.has(key)) { this.creditedStable.add(key); this.credits++ }
    }
    this.previous = current
    return this.completed < this.allowedPasses
  }
}
