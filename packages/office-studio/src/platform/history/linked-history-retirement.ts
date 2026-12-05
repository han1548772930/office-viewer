import type { HistoryEntry, UnitHistory } from './history-types.ts'

export interface LinkedHistoryParticipant {
  id: string
  target: UnitHistory
  generation: number
  entry: HistoryEntry
}

/** Losing one participant makes the shared step unreachable for every owner.
 * Whole-model callbacks older than an applied step cannot cross that boundary:
 * they would restore content on only one side of a move. Redo uses the same
 * prefix rule because its oldest replayable step is at the end of the stack. */
export function planLinkedHistoryRetirement(discarded: readonly HistoryEntry[],
  membersOf: (entry: HistoryEntry) => readonly LinkedHistoryParticipant[] | undefined,
  current: (id: string) => UnitHistory | undefined) {
  const entries = new Set(discarded), pending = [...entries]
  const owners = new Map<string, { target: UnitHistory; undo: number; redo: number }>()
  for (let cursor = 0; cursor < pending.length; cursor++) {
    for (const member of membersOf(pending[cursor]!) ?? []) {
      if (current(member.id) !== member.target || member.target.generation !== member.generation) continue
      for (const direction of ['undo', 'redo'] as const) {
        const stack = member.target[direction], index = stack.indexOf(member.entry)
        if (index < 0) continue
        const owner = owners.get(member.id) ?? { target: member.target, undo: -1, redo: -1 }
        for (let position = owner[direction] + 1; position <= index; position++) {
          const entry = stack[position]!
          if (!entries.has(entry)) { entries.add(entry); pending.push(entry) }
        }
        owner[direction] = Math.max(owner[direction], index)
        owners.set(member.id, owner)
      }
    }
  }
  return {
    ownerIds: [...owners.keys()],
    entries,
    /** Call while all owners are locked, after content validation succeeds. */
    commit() {
      for (const { target, undo, redo } of owners.values()) {
        if (undo >= 0) target.undo.splice(0, undo + 1)
        if (redo >= 0) target.redo.splice(0, redo + 1)
      }
    },
  }
}
