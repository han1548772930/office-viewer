import type { OfficeStudio } from '../../api/office-studio.ts'
import type { OfficeDirectoryMember } from '../collaboration/office-external-access.ts'
import { officeServerPluginForUnit } from '../collaboration/office-server-plugin.ts'
import { protectionCandidates, protectionDirectoryReady } from './sheet-protection-members.ts'

/** Only a local workbook accepts free text. A disconnected session cannot fall back to local IDs. */
export function captureSheetProtectionDirectory(studio: OfficeStudio | undefined, unitId: string) {
  const owner = () => studio && officeServerPluginForUnit(studio, unitId)
  const plugin = owner(), session = plugin?.session(unitId), userId = studio?.currentUserId
  const current = () => (!studio || !studio.isDisposed && studio.currentUserId === userId)
    && owner() === plugin && session === plugin?.session(unitId)
  function read() {
    if (!current()) throw new Error('保护成员的工作簿连接已变化，请重新打开设置。')
    if (!plugin) return
    // The session guard checks identity, view permission and its own lifetime.
    plugin.members(unitId)
    return plugin.state.directories[unitId]
  }
  function candidates(): Map<string, OfficeDirectoryMember> {
    const directory = read()
    if (!directory || !protectionDirectoryReady(directory)) throw new Error(directory?.error ?? '工作簿成员目录尚未就绪。')
    return protectionCandidates(directory.members, userId!)
  }
  async function refresh() {
    if (current() && plugin) await plugin.members(unitId).refresh()
  }
  return { current, connected: !!plugin, read, candidates, refresh }
}

export type SheetProtectionDirectory = ReturnType<typeof captureSheetProtectionDirectory>
