import type { CellRange, DocumentModel, WorkbookModel } from '../../domain/model.ts'
import { hasOfficeSignatures, officeSignatureContentEquivalent, officeSignatureSourcesEqual } from '../signatures/office-signature-source.ts'
import type { SheetThreadWriteScope } from '../../domain/sheet-cell-threads'
import { diffSyncModels } from './sync-mutations'
import { syncAuthorId, syncMoveSource, syncMoveTarget } from './sync-structural-mutations'
import { OfficeServerError, type OfficeServerAction, type OfficeServerPermissionScope, type OfficeServerPolicy, type SyncMutation,
  type SyncPath, type SyncRecord, type SyncValue } from './office-server-protocol'

type SyncCellArea = CellRange & { sheet: string }
interface Targets { path: SyncPath; sheets: Set<string>; entities: Set<string>; cells: Array<{ sheet: string; row: number; column: number }>; commentAreas: SyncCellArea[]; broad: Set<string>; whole: boolean }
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
  const result: Targets = { path, sheets: new Set(), entities: new Set(), cells: [], commentAreas: [], broad: new Set(), whole: path.length === 1 }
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
        const row = owner.row as number, column = owner.col as number
        result.cells.push({ sheet, row, column }); cell = true
        const host = read(model, path.slice(0, index - 1))
        if (record(host) && Array.isArray(host.mergedRanges)) for (const merge of host.mergedRanges) {
          if (!record(merge)) continue
          const { startRow, startCol, endRow, endCol } = merge
          if (typeof startRow === 'number' && typeof startCol === 'number' && typeof endRow === 'number' && typeof endCol === 'number'
            && [startRow, startCol, endRow, endCol].every(Number.isSafeInteger)
            && startRow >= 0 && startCol >= 0 && endRow < 1_048_576 && endCol < 16_384
            && startRow <= row && row <= endRow && startCol <= column && column <= endCol) {
            result.commentAreas.push({ sheet, startRow, startCol, endRow, endCol })
          }
        }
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
      || target.commentAreas.some(area => area.sheet === scope.sheetId && area.startRow <= scope.endRow && scope.startRow <= area.endRow
        && area.startCol <= scope.endColumn && scope.startColumn <= area.endCol)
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
      && target.commentAreas.every(area => area.sheet === scope.sheetId && scope.startRow <= area.startRow && area.endRow <= scope.endRow
        && scope.startColumn <= area.startCol && area.endCol <= scope.endColumn)
  }
}
// Mirrors the server's strict worksheet-comment mutation boundary. Granting
// Comment (ONLYOFFICE spreadsheet Main.js:1463,1523,1567) never grants grid writes.
function directSheetThreadMutation(mutation: SyncMutation): boolean {
  const [workbook, sheet, collection, thread, field, reply, ...tail] = mutation.path
  const keyIs = (segment: SyncPath[number] | undefined, key: string) => segment?.kind === 'key' && segment.value === key
  if (!keyIs(workbook, 'sheets') || sheet?.kind !== 'id' || !keyIs(collection, 'cellThreads')) return false
  if (!thread) return mutation.kind === 'insert'
  if (thread.kind !== 'id') return false
  if (!field) return mutation.kind === 'remove'
  if (!reply) return keyIs(field, 'resolved') ? mutation.kind === 'set' : keyIs(field, 'replies') && mutation.kind === 'insert'
  if (keyIs(field, 'replies') && reply.kind === 'id' && !tail.length) return mutation.kind === 'remove'
  const body = keyIs(field, 'root') ? [reply, ...tail] : keyIs(field, 'replies') && reply.kind === 'id' ? tail : []
  return keyIs(body[0], 'text') && body.length === 1 && (mutation.kind === 'text' || mutation.kind === 'set')
    || keyIs(body[0], 'mentions') && mutation.kind !== 'move'
}

function writesCommentContent(mutation: SyncMutation): boolean {
  const [root, sheet, collection, owner, field, ...tail] = mutation.path
  if (root?.kind !== 'key' || root.value !== 'sheets' || sheet?.kind !== 'id'
    || collection?.kind !== 'key' || collection.value !== 'cellThreads') return false
  if (!tail.length && owner?.kind === 'id' && field?.kind === 'key' && (field.value === 'row' || field.value === 'col')
    && mutation.kind === 'set') return false
  if (!owner && mutation.kind === 'move' && (!mutation.fromPath || mutation.fromPath.length === mutation.path.length
    && prefix(mutation.fromPath, mutation.path))) return false
  return true
}

function threadEntryTarget(scope: SheetThreadWriteScope): Targets {
  const path: SyncPath = [{ kind: 'key', value: 'sheets' }, { kind: 'id', value: scope.sheetId }, { kind: 'key', value: 'cellThreads' }]
  const entities = new Set([scope.sheetId])
  if (scope.rootId) {
    const owner = `sheet-thread:${scope.rootId.replace(/[{}]/g, '').toLowerCase()}`
    path.push({ kind: 'id', value: owner }); entities.add(owner)
  }
  return { path, entities, sheets: new Set([scope.sheetId]), broad: new Set(), whole: false,
    cells: [{ sheet: scope.sheetId, row: scope.row, column: scope.col }],
    commentAreas: scope.range ? [{ ...scope.range, sheet: scope.sheetId }] : [] }
}

/** Projection for local interactions; the server rechecks the same targets and
 * authored Office protection against its confirmed version before committing. */
export function assertSyncPolicyChange(policy: OfficeServerPolicy, userId: string, before?: SyncRecord, after?: SyncRecord,
  threadScope?: SheetThreadWriteScope): void {
  if (policy.validUntil !== undefined && Date.now() >= policy.validUntil) throw new OfficeServerError('EXTERNAL_ACCESS_EXPIRED', '外部访问已到期。', 401)
  if (before && after) {
    const old = before as unknown as WorkbookModel | DocumentModel, next = after as unknown as WorkbookModel | DocumentModel
    const sourceChanged = !officeSignatureSourcesEqual(old.nativeSignature, next.nativeSignature)
    const signed = hasOfficeSignatures(old) || hasOfficeSignatures(next)
    if (signed
      && !officeSignatureContentEquivalent(old, next)) {
      throw new OfficeServerError('SIGNATURE_CONTENT_LOCKED', '请先单独移除数字签名，再同步作者内容修改。', 403)
    }
    if (sourceChanged && signed) {
      if (!policy.canManage || !policy.capabilities.manage) throw new OfficeServerError('PERMISSION_DENIED', '管理数字签名需要文档管理权限。', 403)
      if (threadScope) throw new OfficeServerError('PERMISSION_DENIED', '评论操作不能管理数字签名。', 403)
    }
  }
  if (policy.ownerUserId === userId) return
  const grants = policy.grants.filter(grant => grant.userId === userId || grant.userId === '*').map(grant => policy.actionCeiling
    ? { ...grant, actions: grant.actions.filter(action => policy.actionCeiling!.includes(action)) } : grant)
  const edit = grants.filter(grant => grant.actions.includes('edit')), comment = grants.filter(grant => grant.actions.includes('comment'))
  const check = (target: Targets, direct: boolean, writesComment = direct) => {
    const applicable = direct && comment.some(grant => !grant.deny && covers(grant.scope, target)) ? comment : edit
    if (writesComment && comment.some(grant => grant.deny && intersects(grant.scope, target))
      || applicable.some(grant => grant.deny && intersects(grant.scope, target))
      || !applicable.some(grant => !grant.deny && covers(grant.scope, target))) {
      throw new OfficeServerError('PERMISSION_DENIED', '本次修改包含后端权限禁止编辑或评论的范围或对象。', 403)
    }
  }
  if (!before || !after) {
    if (threadScope) { check(threadEntryTarget(threadScope), true); return }
    if (policy.capabilities.edit && (!policy.actionCeiling || policy.actionCeiling.includes('edit')) || edit.some(grant => !grant.deny)) return
    throw new OfficeServerError('PERMISSION_DENIED', '后端权限禁止编辑此文档。', 403)
  }
  const mutations = diffSyncModels(before, after)
  const workbook = before.kind === 'workbook'
  if (threadScope && (!workbook || mutations.some(mutation => !directSheetThreadMutation(mutation)))) {
    throw new OfficeServerError('PERMISSION_DENIED', '评论操作不能修改工作表数据或评论锚点。', 403)
  }
  for (const mutation of mutations) for (const path of syncMutationPermissionPaths(mutation)) {
    check(targets(before, after, path), workbook && directSheetThreadMutation(mutation), workbook && writesCommentContent(mutation))
  }
}
export function assertSyncPolicyAction(policy: OfficeServerPolicy, action: OfficeServerAction): void {
  if (policy.validUntil !== undefined && Date.now() >= policy.validUntil) throw new OfficeServerError('EXTERNAL_ACCESS_EXPIRED', '外部访问已到期。', 401)
  if (!policy.capabilities[action] || policy.actionCeiling && !policy.actionCeiling.includes(action)) {
    throw new OfficeServerError('PERMISSION_DENIED', '后端当前权限禁止执行此操作。', 403)
  }
}

/** Checks the actual author and its ancestors for one server-authorized action. */
export function assertSyncPolicyPath(policy: OfficeServerPolicy, userId: string, action: OfficeServerAction, before: SyncRecord,
  after: SyncRecord, path: SyncPath): void {
  if (path.length === 1 || policy.capabilities[action] || policy.actionCeiling && !policy.actionCeiling.includes(action)) {
    assertSyncPolicyAction(policy, action)
    return
  }
  if (policy.validUntil !== undefined && Date.now() >= policy.validUntil) {
    throw new OfficeServerError('EXTERNAL_ACCESS_EXPIRED', '外部访问已到期。', 401)
  }
  if (policy.ownerUserId === userId) return
  const target = targets(before, after, path)
  const applicable = policy.grants.filter(grant => (grant.userId === userId || grant.userId === '*') && grant.actions.includes(action))
  if (applicable.some(grant => grant.deny && intersects(grant.scope, target))
    || !applicable.some(grant => !grant.deny && covers(grant.scope, target))) {
    throw new OfficeServerError('PERMISSION_DENIED', '本次修改包含后端权限禁止修改的范围或对象。', 403)
  }
}
