import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import { OfficeServerError } from '../features/collaboration/office-server-protocol.ts'
import { officeServerPluginForUnit } from '../features/collaboration/office-server-plugin.ts'
import { pdfServerUnitsFor } from './pdf-server-facade.ts'

export const OFFICE_CHAT_COMMANDS = {
  send: 'office.operation.send-chat', refresh: 'office.operation.refresh-chat', earlier: 'office.operation.chat-earlier',
  read: 'office.operation.mark-chat-read',
} as const
export function registerOfficeChatCommands(studio: OfficeStudio): Disposable {
  const registrations = Object.entries(OFFICE_CHAT_COMMANDS).map(([action, id]) => studio.registerCommand(id,
    async (input: { unitId: string; text?: string; sequence?: number }) => {
      if (!input || typeof input.unitId !== 'string' || action === 'send' && typeof input.text !== 'string') throw new TypeError('聊天命令参数无效。')
      const plugin = officeServerPluginForUnit(studio.authority, input.unitId)
      const chat = plugin?.chat(input.unitId) ?? pdfServerUnitsFor(studio).chat(input.unitId)
      if (!chat) throw new OfficeServerError('SYNC_NOT_READY', '聊天所属文档未连接协作服务。')
      if (action === 'send') await chat.send(input.text!)
      else if (action === 'earlier') await chat.loadEarlier()
      else if (action === 'read') { if (typeof input.sequence !== 'number') throw new TypeError('聊天已读位置无效。'); chat.markRead(input.sequence) }
      else await chat.latest()
      return true
    }, { asynchronous: true }))
  return { dispose: () => { for (const registration of registrations) registration.dispose() } }
}
