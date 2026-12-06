import { OfficeServerError, type SyncMutation, type SyncPath, type SyncValue } from './office-server-protocol'
import { syncAuthorId, syncMoveSource, syncMoveTarget, syncPathPrefix, syncSamePath } from './sync-structural-mutations'

const revisionRoot: SyncPath = [{ kind: 'key', value: 'metadata' }, { kind: 'key', value: 'documentRevisions' }]
const revisionCollections = new Set(['changes', 'paragraphs', 'paragraphFormats', 'tableRows', 'tableDeletions', 'tableFormats',
  'notes', 'noteDeletions', 'noteMoves', 'bodyMarkers', 'unresolved'])
const stories = new Set(['blocks', 'sectionHeaderFooters', 'footnotes', 'endnotes'])

function collection(path: SyncPath): boolean {
  const name = path[revisionRoot.length]
  return !!name && name.kind === 'key' && revisionCollections.has(name.value) && syncPathPrefix(revisionRoot, path)
}

function mutationTargets(mutation: SyncMutation): SyncPath[] {
  if (mutation.kind === 'move') return [syncMoveSource(mutation), syncMoveTarget(mutation)]
  const id = mutation.kind === 'insert' && syncAuthorId(mutation.value)
  return [id ? [...mutation.path, { kind: 'id', value: id }] : mutation.path]
}

function contentTargets(mutations: readonly SyncMutation[]): SyncPath[] {
  return mutations.flatMap(mutationTargets).flatMap(path => {
    const start = path[0]
    if (start?.kind !== 'key' || !stories.has(start.value)) return []
    // Run-relative deltas within one paragraph share global revision offsets.
    // A row or block removal uses its full ancestor path.
    const runs = path.findIndex(part => part.kind === 'key' && part.value === 'runs')
    return [runs < 0 ? path : path.slice(0, runs)]
  })
}

function removedTableRows(mutations: readonly SyncMutation[]): Set<string> {
  const rows = new Set<string>()
  for (const item of mutations) {
    if (item.kind !== 'remove') continue
    const table = item.path.at(-5), row = item.path.at(-1)
    if (table?.kind === 'id' && row?.kind === 'id'
      && item.path.slice(-4, -1).every((segment, index) => segment.kind === 'key' && segment.value === ['metadata', 'table', 'rows'][index])) {
      rows.add(JSON.stringify([table.value, row.value]))
    }
  }
  return rows
}

function losesArchivedBoundary(mutations: readonly SyncMutation[], removed: ReadonlySet<string>): boolean {
  if (!removed.size) return false
  const referencesRemoved = (value: SyncValue) => value && typeof value === 'object' && !Array.isArray(value)
    && value.kind === 'deletion' && typeof value.tableId === 'string' && typeof value.beforeRowId === 'string'
    && removed.has(JSON.stringify([value.tableId, value.beforeRowId]))
  return mutations.some(item => {
    const name = item.path[revisionRoot.length]
    return (item.kind === 'set' || item.kind === 'insert') && collection(item.path) && name?.value === 'tableRows'
      && (Array.isArray(item.value) ? item.value.some(referencesRemoved) : referencesRemoved(item.value))
  })
}

/** Cross-paragraph review changes can replay independently. A coincident edit
 * needs an explicit decision before either peer publishes stale UTF-16 evidence. */
export function assertDocumentRevisionReplay(incoming: readonly SyncMutation[], remote: readonly SyncMutation[],
  equivalent: (left: unknown, right: unknown) => boolean): void {
  const tracks = (mutations: readonly SyncMutation[]) => mutations.some(mutation => syncPathPrefix(revisionRoot, mutation.path))
  if (!tracks(incoming) && !tracks(remote)) return
  if (equivalent(incoming, remote)) return
  const overlaps = (left: SyncPath, right: SyncPath) => syncPathPrefix(left, right) || syncPathPrefix(right, left)
  const localPaths = contentTargets(incoming), remotePaths = contentTargets(remote)
  if (localPaths.some(left => remotePaths.some(right => overlaps(left, right)))) {
    throw new OfficeServerError('REVISION_CONFLICT', '同一正文段或表格行与修订并发变化，请在确认版本中合并。', 409)
  }
  if (losesArchivedBoundary(incoming, removedTableRows(remote)) || losesArchivedBoundary(remote, removedTableRows(incoming))) {
    throw new OfficeServerError('REVISION_CONFLICT', '并发删行改变了归档行的位置，请在确认版本中合并。', 409)
  }
  const reviewTargets = (mutations: readonly SyncMutation[]) => mutations.flatMap(mutationTargets)
    .filter(path => collection(path) && path[revisionRoot.length + 1]?.kind === 'id')
  const remoteReview = reviewTargets(remote)
  if (reviewTargets(incoming).some(left => remoteReview.some(right => overlaps(left, right)))) {
    throw new OfficeServerError('REVISION_CONFLICT', '同一条文档修订被不同事务修改，请在确认版本中裁决。', 409)
  }
}

/** Optional review arrays may be created for the first time by both peers. */
export function mergeCreatedDocumentRevisionCollection(incoming: SyncMutation, remote: SyncMutation,
  localLater: boolean, equivalent: (left: unknown, right: unknown) => boolean): SyncMutation[] | undefined {
  if (incoming.kind !== 'set' || remote.kind !== 'set' || incoming.path.length !== revisionRoot.length + 1
    || !collection(incoming.path) || !syncSamePath(incoming.path, remote.path)) return undefined
  const owners = (value: SyncValue) => {
    if (!Array.isArray(value)) return undefined
    const ids = value.map(syncAuthorId)
    return ids.every((id): id is string => !!id) && new Set(ids).size === ids.length ? ids : undefined
  }
  const local = owners(incoming.value), confirmed = owners(remote.value)
  if (!local || !confirmed || !Array.isArray(incoming.value)) return undefined
  if (equivalent(incoming.value, remote.value)) return []
  const existing = new Set(confirmed)
  if (local.some(id => existing.has(id))) {
    throw new OfficeServerError('REVISION_CONFLICT', '并发创建的文档修订包含重复身份。', 409)
  }
  const beforeId = localLater ? null : confirmed[0] ?? null
  return incoming.value.map(value => ({ kind: 'insert', path: incoming.path, value, beforeId }))
}
