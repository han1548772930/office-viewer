import { diffSyncModels } from './sync-mutations'
import { syncAuthorId, syncMoveSource, syncMoveTarget } from './sync-structural-mutations'
import { OfficeServerError, type OfficeServerAction, type OfficeServerPermissionScope, type OfficeServerPolicy, type SyncMutation,
  type SyncPath, type SyncRecord, type SyncValue } from './office-server-protocol'

interface Targets { path: SyncPath; sheets: Set<string>; entities: Set<string>; cells: Array<{ sheet: string; row: number; column: number }>; broad: Set<string>; whole: boolean }
function read(model: SyncRecord, path: SyncPath): SyncValue | undefined {
  let current: SyncValue | undefined = model
  for (const segment of path) {
    if (segment.kind === 'key' && current && typeof current === 'object' && !Array.isArray(current)) current = current[segment.value]
    else if (Array.isArray(current)) current = segment.kind === 'index' ? current[segment.value] : current.find(item => item && typeof item === 'object' && !Array.isArray(item) && item.id === segment.value)
    else return undefined
  }
  return current
}
const record = (value: SyncValue | undefined): value is SyncRecord => Boolean(value && typeof value === 'object' && !Array.isArray(value))
const prefix = (a: SyncPath, b: SyncPath): boolean => a.length <= b.length && a.every((value, index) => value.kind === b[index]?.kind && value.value === b[index]?.value)
function pathEntity(path: SyncPath, index: number): string | undefined {
  const segment = path[index], root = path[0]
  if (segment?.kind === 'id' || segment?.kind === 'key' && index === 1 && root?.kind === 'key'
    && ['sectionHeaderFooters', 'footnotes', 'endnotes'].includes(root.value)) return segment.value
  return undefined
}
export function syncMutationPermissionPaths(mutation: SyncMutation): SyncPath[] {
  if (mutation.kind === 'move') return [syncMoveSource(mutation), syncMoveTarget(mutation)]
  const id = mutation.kind === 'insert' ? syncAuthorId(mutation.value) : undefined
  return [id ? [...mutation.path, { kind: 'id', value: id }] : mutation.path]
}
function targets(before: SyncRecord, after: SyncRecord, path: SyncPath): Targets {
  const result: Targets = { path, sheets: new Set(), entities: new Set(), cells: [], broad: new Set(), whole: path.length === 1 }
  let sheet: string | undefined, cell = false
  for (let index = 0; index < path.length; index++) {
    const segment = path[index]!, previous = path[index - 1]
    const entity = pathEntity(path, index)
    if (entity !== undefined) result.entities.add(entity)
    if (segment.kind === 'id') {
      if (previous?.kind === 'key' && previous.value === 'sheets') { sheet = segment.value; result.sheets.add(sheet) }
    }
    for (const model of [before, after]) {
      const owner = read(model, path.slice(0, index + 1))
      if (!record(owner)) continue
      if (typeof owner.id === 'string') result.entities.add(owner.id)
      if (sheet && previous?.kind === 'key' && previous.value === 'cellThreads' && (segment.kind === 'id' || segment.kind === 'index')
        && Number.isSafeInteger(owner.row) && Number.isSafeInteger(owner.col)) {
        result.cells.push({ sheet, row: owner.row as number, column: owner.col as number }); cell = true
      }
      for (const key of ['sheetId', 'hostSheetId']) if (typeof owner[key] === 'string') { result.sheets.add(owner[key]); result.broad.add(owner[key]) }
    }
    if (previous?.kind === 'key' && previous.value === 'cells' && segment.kind === 'key' && sheet) {
      const match = /^(\d+):(\d+)$/.exec(segment.value)
      if (match) { result.cells.push({ sheet, row: Number(match[1]), column: Number(match[2]) }); cell = true }
    }
  }
  if (sheet && !cell) result.broad.add(sheet)
  const pending = [read(before, path), read(after, path)]; let count = 0
  while (pending.length) {
    if (++count > 2_000_000) throw new OfficeServerError('RESOURCE_LIMIT', '权限目标超过节点预算。')
    const value = pending.pop()
    if (Array.isArray(value)) for (const child of value) pending.push(child)
    else if (record(value)) {
      for (const field of ['id', 'shapeId', 'imageId', 'chartId', 'controlId', 'sectionId', 'noteId']) if (typeof value[field] === 'string') result.entities.add(value[field])
      if (sheet && typeof value.row === 'number' && typeof value.col === 'number') result.cells.push({ sheet, row: value.row, column: value.col })
      for (const child of Object.values(value)) pending.push(child)
    }
  }
  return result
}
function inside(scope: Extract<OfficeServerPermissionScope, { kind: 'range' }>, cell: Targets['cells'][number]): boolean {
  return cell.sheet === scope.sheetId && cell.row >= scope.startRow && cell.row <= scope.endRow && cell.column >= scope.startColumn && cell.column <= scope.endColumn
}
function intersects(scope: OfficeServerPermissionScope, target: Targets): boolean {
  if (target.whole || scope.kind === 'unit') return true
  switch (scope.kind) {
    case 'path': return prefix(scope.path, target.path) || prefix(target.path, scope.path)
    case 'sheet': return target.sheets.has(scope.sheetId)
    case 'entity': return target.entities.has(scope.id)
    case 'range': return target.broad.has(scope.sheetId) || target.cells.some(cell => inside(scope, cell))
  }
}
function covers(scope: OfficeServerPermissionScope, target: Targets): boolean {
  if (scope.kind === 'unit') return true
  if (target.whole) return false
  switch (scope.kind) {
    case 'path': return prefix(scope.path, target.path)
    case 'entity': return target.path.some((_, index) => pathEntity(target.path, index) === scope.id)
    case 'sheet': return target.sheets.size > 0 && [...target.sheets].every(sheet => sheet === scope.sheetId)
      && target.path.some((segment, index) => segment.kind === 'key' && segment.value === 'sheets' && target.path[index + 1]?.kind === 'id' && target.path[index + 1]?.value === scope.sheetId)
    case 'range': return !target.broad.size && target.cells.length > 0 && target.cells.every(cell => inside(scope, cell))
  }
}
/** Projection for local interactions; the server rechecks the same targets and
 * authored Office protection against its confirmed version before committing. */
export function assertSyncPolicyChange(policy: OfficeServerPolicy, userId: string, before?: SyncRecord, after?: SyncRecord): void {
  if (policy.ownerUserId === userId) return
  const grants = policy.grants.filter(grant => (grant.userId === userId || grant.userId === '*') && grant.actions.includes('edit'))
  if (!before || !after) {
    if (policy.capabilities.edit || grants.some(grant => !grant.deny)) return
    throw new OfficeServerError('PERMISSION_DENIED', '后端权限禁止编辑此文档。', 403)
  }
  for (const mutation of diffSyncModels(before, after)) for (const path of syncMutationPermissionPaths(mutation)) {
    const target = targets(before, after, path)
    if (grants.some(grant => grant.deny && intersects(grant.scope, target)) || !grants.some(grant => !grant.deny && covers(grant.scope, target))) throw new OfficeServerError('PERMISSION_DENIED', '本次修改包含后端权限禁止编辑的范围或对象。', 403)
  }
}
export function assertSyncPolicyAction(policy: OfficeServerPolicy, action: OfficeServerAction): void {
  if (!policy.capabilities[action]) throw new OfficeServerError('PERMISSION_DENIED', '后端当前权限禁止执行此操作。', 403)
}
