import { OfficeServerError, type SyncVersion, type SyncVersionPage } from '../collaboration/office-server-protocol'

export interface HistoryVersionList { versions: SyncVersion[]; hasMore: boolean }

function orderedUnique(versions: readonly SyncVersion[]): SyncVersion[] {
  const byRevision = new Map<number, SyncVersion>()
  for (const version of versions) {
    const previous = byRevision.get(version.revision)
    if (previous && (previous.timestamp !== version.timestamp || (previous.userId ?? null) !== (version.userId ?? null)
      || (previous.label ?? null) !== (version.label ?? null))) throw new OfficeServerError('PROTOCOL_INVALID', '同一历史版本返回了不同的身份或时间。')
    byRevision.set(version.revision, { ...version })
  }
  return [...byRevision.values()].sort((a, b) => b.revision - a.revision)
}

/** Refresh retains the loaded tail only while the new head overlaps it. A
 * long offline interval cannot leave an unrecorded gap behind the page cursor. */
export function refreshHistoryVersionList(previous: HistoryVersionList, page: SyncVersionPage): HistoryVersionList {
  const head = new Set(page.versions.map(version => version.revision))
  const overlaps = previous.versions.some(version => head.has(version.revision))
  return overlaps && page.hasMore
    ? { versions: orderedUnique([...page.versions, ...previous.versions.filter(version => version.revision <= page.revision)]), hasMore: previous.hasMore }
    : { versions: orderedUnique(page.versions), hasMore: page.hasMore }
}

export function appendHistoryVersionPage(previous: HistoryVersionList, page: SyncVersionPage, cursor: number): HistoryVersionList {
  if (!previous.versions.length || previous.versions.at(-1)?.revision !== cursor
    || page.versions.some(version => version.revision >= cursor)) throw new OfficeServerError('HISTORY_PAGE_CHANGED', '历史分页游标已变化，请重新加载。')
  return { versions: orderedUnique([...previous.versions, ...page.versions]), hasMore: page.hasMore }
}
