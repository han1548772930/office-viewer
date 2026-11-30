import {
  decodeSyncPath, OFFICE_SERVER_ACTIONS, OfficeServerError, syncIdentity,
  type OfficeServerAction, type OfficeServerGrant, type OfficeServerPermissionScope,
} from './office-server-protocol'

export interface OfficePermissionRuleDraft {
  userId: string
  kind: OfficeServerPermissionScope['kind']
  sheetId: string
  entityId: string
  startRow: number | null
  endRow: number | null
  startColumn: number | null
  endColumn: number | null
  path: string
  actions: OfficeServerAction[]
  deny: boolean
}

export function officePermissionRuleDraft(grant?: OfficeServerGrant): OfficePermissionRuleDraft {
  const scope = grant?.scope
  const range = scope?.kind === 'range' ? scope : undefined
  return {
    userId: grant?.userId ?? '', kind: scope?.kind ?? 'unit',
    sheetId: scope?.kind === 'sheet' || scope?.kind === 'range' ? scope.sheetId : '',
    entityId: scope?.kind === 'entity' ? scope.id : '',
    startRow: (range?.startRow ?? 0) + 1, endRow: (range?.endRow ?? 0) + 1,
    startColumn: (range?.startColumn ?? 0) + 1, endColumn: (range?.endColumn ?? 0) + 1,
    path: scope?.kind === 'path' ? JSON.stringify(scope.path, null, 2) : '',
    actions: grant ? [...grant.actions] : ['view'],
    deny: grant?.deny ?? false,
  }
}

function invalid(message: string): never {
  throw new OfficeServerError('POLICY_RULE_INVALID', message)
}

function cellIndex(value: number | null, limit: number): number {
  if (value === null || !Number.isSafeInteger(value) || value < 1 || value > limit) invalid('请填写有效的工作表行号和列号。')
  return value - 1
}

export function compileOfficePermissionRule(draft: OfficePermissionRuleDraft, grantId: string, sheetIds: ReadonlySet<string>): OfficeServerGrant {
  const actions = [...new Set(draft.actions)]
  if (!actions.length || actions.some(action => !OFFICE_SERVER_ACTIONS.includes(action))) invalid('请至少选择一项有效操作。')
  const userId = syncIdentity(draft.userId.trim(), '用户标识')
  let scope: OfficeServerPermissionScope
  switch (draft.kind) {
    case 'unit': scope = { kind: 'unit' }; break
    case 'entity': scope = { kind: 'entity', id: syncIdentity(draft.entityId.trim(), '对象标识') }; break
    case 'path': {
      let parsed: unknown
      try { parsed = JSON.parse(draft.path) }
      catch { invalid('模型路径必须是有效的 JSON 段数组。') }
      scope = { kind: 'path', path: decodeSyncPath(parsed) }
      break
    }
    case 'sheet':
    case 'range': {
      const sheetId = syncIdentity(draft.sheetId, '工作表标识')
      if (!sheetIds.has(sheetId)) invalid('请选择当前工作簿内的工作表。')
      if (draft.kind === 'sheet') { scope = { kind: 'sheet', sheetId }; break }
      const startRow = cellIndex(draft.startRow, 1_048_576), endRow = cellIndex(draft.endRow, 1_048_576)
      const startColumn = cellIndex(draft.startColumn, 16_384), endColumn = cellIndex(draft.endColumn, 16_384)
      if (endRow < startRow || endColumn < startColumn) invalid('范围的结束行列需要大于或等于起始行列。')
      scope = { kind: 'range', sheetId, startRow, endRow, startColumn, endColumn }
      break
    }
    default: return invalid('未知的权限作用范围。')
  }
  return { grantId: syncIdentity(grantId, '规则标识'), userId, scope, actions, deny: draft.deny }
}
