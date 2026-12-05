export interface HistoryEntry {
  label: string
  undo: () => void
  redo: () => void
  before: number
  after: number
}

export interface HistorySavepoint {
  readonly unitId: string
  readonly revision: number
  /** Distinguishes a reopened document from an earlier history using the same ID. */
  readonly generation: number
}

export interface UnitHistory {
  undo: HistoryEntry[]
  redo: HistoryEntry[]
  revision: number
  savedRevision: number
  generation: number
}

/** Prepared updates to snapshot owners participate in the content publication. */
export interface HistorySnapshotPublication {
  /** Recheck all participants after preparation and before the first write. */
  check?(): void
  commit(): void
  rollback(): void
}

/** Preparation must finish validation before any participating model is changed.
 * Rollback restores the captured state even when commit throws after a write. */
export interface LinkedHistoryChange {
  unitId: string
  prepare(direction: 'initial' | 'undo' | 'redo'): HistorySnapshotPublication
  /** Existing snapshot owners use these identities to refresh derived caches. */
  callbacks?: Pick<HistoryEntry, 'undo' | 'redo'>
}
