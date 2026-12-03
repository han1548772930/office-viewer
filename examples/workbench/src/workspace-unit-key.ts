import { toRaw } from 'vue'

/** Content snapshots and history generations change within one open unit.
 * Reopening the same ID replaces its history owner and mounts a fresh host. */
export function createWorkspaceUnitKey() {
  const owners = new WeakMap<object, number>()
  let sequence = 0
  return (kind: 'workbook' | 'document', unitId: string | undefined, owner: object | undefined): string => {
    if (!owner) return `${kind}:${unitId ?? ''}:pending`
    const rawOwner = toRaw(owner)
    let number = owners.get(rawOwner)
    if (number === undefined) { number = ++sequence; owners.set(rawOwner, number) }
    return `${kind}:${unitId ?? ''}:${number}`
  }
}
