import type { DocumentNoteLabel } from '../notes/document-note-numbering'

interface StableNoteCandidate<Checkpoint> {
  checkpoint: Checkpoint
  references: Array<readonly [string, number]>
  pageCount: number
  released: readonly string[]
  together: boolean
  firstPassEquivalent?: boolean
}

/** Monotone floors break joint body/note cycles, but a temporary reservation
 * can push a source beyond its eventual legal page. After a complete fixed
 * point, test releasing the floors together, then individual floors if needed. Keep
 * only a stable candidate with earlier source-order references (or fewer pages
 * at the same references); rejected trials restore the complete saved state.
 * The owner supplies a finite total-pass budget and an immutable checkpoint. */
export class DocumentNoteReferenceRelaxation<Checkpoint> {
  private baseline?: StableNoteCandidate<Checkpoint>
  private readonly attempted = new Set<string>()
  private attemptedTogether = false

  get pending(): boolean { return this.baseline !== undefined }

  hasCandidate(labels: ReadonlyMap<string, DocumentNoteLabel>, references: ReadonlyMap<string, number>, floors: ReadonlyMap<string, number>): boolean {
    const roots = this.roots(labels, references, floors)
    return roots.some(root => !this.attempted.has(root.runId)) || roots.length > 1 && !this.attemptedTogether
  }

  begin(labels: ReadonlyMap<string, DocumentNoteLabel>, references: ReadonlyMap<string, number>, floors: ReadonlyMap<string, number>,
    pageCount: number, checkpoint: Checkpoint): readonly string[] | undefined {
    if (this.baseline) throw new Error('未完成的注释引用回填试排不能开始另一候选。')
    const roots = this.roots(labels, references, floors)
    const together = roots.length > 1 && !this.attemptedTogether
    let next: typeof roots[number] | undefined
    for (let index = roots.length - 1; index >= 0; index--) {
      const root = roots[index]!
      if (!this.attempted.has(root.runId)) { next = root; break }
    }
    let release: string[]
    if (together) { this.attemptedTogether = true; release = roots.map(root => root.runId) }
    else if (next) { this.attempted.add(next.runId); release = [next.runId] }
    else return undefined
    this.baseline = { checkpoint, pageCount, released: release, together, references: [...labels].flatMap(([key, label]) => {
      const page = references.get(key)
      return !label.reference.host && !label.reference.linked && page !== undefined ? [[key, page] as const] : []
    }) }
    return release
  }

  /** If removing every floor leaves the opening joint state unchanged, none
   * of those floors bound that state. Avoid one full-document replay per note.
   * A trial that first changes geometry and later returns cannot use this proof. */
  observePass(equivalent: boolean): void {
    if (this.baseline && this.baseline.firstPassEquivalent === undefined) this.baseline.firstPassEquivalent = equivalent
  }

  /** Missing roots and a later first changed source cannot improve the saved
   * layout. No partially converged candidate reaches this method. */
  settle(references: ReadonlyMap<string, number>, pageCount: number): Checkpoint | undefined {
    const baseline = this.baseline
    if (!baseline) return undefined
    let order = 0
    for (const [key, page] of baseline.references) {
      const current = references.get(key)
      if (current === undefined || !Number.isSafeInteger(current) || current < 0) return this.reject()
      if (!order && current !== page) order = current < page ? -1 : 1
    }
    if (order > 0 || order === 0 && pageCount >= baseline.pageCount) {
      if (baseline.together && baseline.firstPassEquivalent) for (const runId of baseline.released) this.attempted.add(runId)
      return this.reject()
    }
    this.baseline = undefined; this.attempted.clear(); this.attemptedTogether = false
    return undefined
  }

  reject(): Checkpoint | undefined {
    const checkpoint = this.baseline?.checkpoint
    this.baseline = undefined
    return checkpoint
  }

  private roots(labels: ReadonlyMap<string, DocumentNoteLabel>, references: ReadonlyMap<string, number>, floors: ReadonlyMap<string, number>) {
    return [...labels].flatMap(([key, label]) => {
      const page = references.get(key), runId = label.reference.run.id, floor = floors.get(runId) ?? 0
      return !label.reference.host && !label.reference.linked && page !== undefined && page > 0 && floor > 0 ? [{ key, runId }] : []
    })
  }
}
