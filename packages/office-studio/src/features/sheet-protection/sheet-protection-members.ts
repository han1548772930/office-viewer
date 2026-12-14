import { formatProtectionUserIds } from './range-protection.ts'
import type { OfficeDirectoryMember } from '../collaboration/office-external-access.ts'

export function protectionDirectoryReady(state?: { ready: boolean; loading: boolean; error?: string }) {
  return !!state?.ready && !state.loading && !state.error
}

/** Parse newly typed IDs only. An existing opaque subject ID must never be split on a delimiter. */
export function addProtectionMembers(previous: readonly string[], input: string, currentUser: string) {
  const additions = formatProtectionUserIds(input)
  if (additions.some(id => id.length > 255)) throw new RangeError('用户 ID 不能超过 255 个字符。')
  const result = new Set(previous)
  for (const id of additions) if (id !== currentUser) result.add(id)
  return [...result]
}

/** Membership is independent of presence. Ambiguous identities cannot be granted access. */
export function protectionCandidates(members: readonly OfficeDirectoryMember[], currentUser: string) {
  const byId = new Map<string, OfficeDirectoryMember>()
  const seen = new Set<string>()
  for (const member of members) {
    const id = member.userId
    if (seen.has(id)) { byId.delete(id); continue }
    seen.add(id)
    if (id && id.length <= 255 && id === id.trim() && id !== currentUser && member.available
      && (member.role === 1 || member.role === 2)) byId.set(id, member)
  }
  return byId
}

export function searchProtectionMembers(members: ReadonlyMap<string, OfficeDirectoryMember>, search: string) {
  const term = search.trim().toLocaleLowerCase()
  return [...members.values()].filter(member => !term || member.displayName.toLocaleLowerCase().includes(term)
    || member.userId.toLocaleLowerCase().includes(term))
}

/** Preserve imported grants verbatim. New grants must be in the current unit directory. */
export function validateProtectionGrants(previous: readonly string[], next: readonly string[],
  candidates: ReadonlyMap<string, OfficeDirectoryMember>) {
  const original = new Set(previous)
  for (const id of next) if (!original.has(id) && !candidates.has(id)) {
    throw new Error('保护规则只能添加当前工作簿中有编辑权限的其他成员。')
  }
}
