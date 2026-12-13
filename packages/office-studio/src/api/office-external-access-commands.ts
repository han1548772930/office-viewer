import { pdfServerUnitsFor } from './pdf-server-facade.ts'
import type { OfficeStudio } from './office-studio'
import type { Disposable } from './events'
import { officeServerPluginForUnit } from '../features/collaboration/office-server-plugin'
import { OfficeServerError } from '../features/collaboration/office-server-protocol'
import type { OfficeDirectoryQuery, OfficeExternalAccessCreate, OfficeExternalAccessUpdate } from '../features/collaboration/office-external-access'

export const OFFICE_EXTERNAL_ACCESS_COMMANDS = {
  create: 'office.operation.create-external-access', update: 'office.operation.update-external-access',
  list: 'office.operation.list-external-access', members: 'office.operation.query-members', rename: 'office.operation.rename-guest',
} as const
export interface OfficeExternalAccessCommandInput {
  unitId: string; create?: OfficeExternalAccessCreate; update?: OfficeExternalAccessUpdate
  signal?: AbortSignal; accessId?: string; query?: OfficeDirectoryQuery; append?: boolean; displayName?: string
}
export function registerOfficeExternalAccessCommands(studio: OfficeStudio): Disposable {
  const registrations = Object.entries(OFFICE_EXTERNAL_ACCESS_COMMANDS).map(([action, id]) => studio.registerCommand(id,
    async (input: OfficeExternalAccessCommandInput) => {
      if (!input || typeof input.unitId !== 'string') throw new TypeError('外部访问命令参数无效。')
      const plugin = officeServerPluginForUnit(studio.authority, input.unitId)
      if (!plugin && action === 'members' && input.query && pdfServerUnitsFor(studio).binding(input.unitId)) {
        return pdfServerUnitsFor(studio).queryMembers(input.unitId, input.query, input.signal)
      }
      if (!plugin) throw new OfficeServerError('SYNC_NOT_READY', '文档未连接协作服务。')
      const members = plugin.members(input.unitId)
      if (action === 'create' && input.create) return members.create(input.create)
      if (action === 'update' && input.update && input.accessId) return members.update(input.accessId, input.update)
      if (action === 'members' && input.query) return members.query(input.query)
      if (action === 'list') { await members.loadAccess(input.append); return true }
      if (action === 'rename' && typeof input.displayName === 'string') { await plugin.renameExternalIdentity(input.unitId, input.displayName); return true }
      throw new TypeError('外部访问命令缺少操作参数。')
    }, { asynchronous: true }))
  registrations.push(studio.registerCommand('office.operation.read-pdf-mention',
    ({ unitId, pageId, annotationId }: { unitId: string; pageId: string; annotationId: string }) =>
      pdfServerUnitsFor(studio).markRead(unitId, pageId, annotationId)))
  return { dispose: () => registrations.forEach(registration => registration.dispose()) }
}
