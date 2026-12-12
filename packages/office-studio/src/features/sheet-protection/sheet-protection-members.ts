import { formatProtectionUserIds } from './range-protection.ts'

/** Parse newly typed IDs only. An existing opaque subject ID must never be split on a delimiter. */
export function addProtectionMembers(previous: readonly string[], input: string, currentUser: string) {
  const additions = formatProtectionUserIds(input)
  if (additions.some(id => id.length > 255)) throw new RangeError('用户 ID 不能超过 255 个字符。')
  const result = new Set(previous)
  for (const id of additions) if (id !== currentUser) result.add(id)
  return [...result]
}
