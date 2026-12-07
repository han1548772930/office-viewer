import { shallowReactive, watchEffect } from 'vue'
import type { OfficeStudio } from './office-studio.ts'
import type { Disposable } from './events.ts'
import { bindExternalWorkbookLinkRuntime, WORKBOOK_EXTERNAL_LINK_COMMANDS, type ExternalWorkbookLinkCommandInput } from './sheet-external-link-commands.ts'
import { bindWorkbookCommandGuard } from './workbook-command-guards.ts'
import { workbookExternalLinkTarget } from '../domain/sheet-external-links.ts'
import { canNativeWorkbookStructure } from '../features/sheet-protection/workbook-native-capabilities.ts'
import { canViewWorksheetProtection } from '../features/sheet-protection/range-protection.ts'
import { WorkbookExternalLinkRefresh, type ExternalLinkRefreshTarget } from '../features/sheet-workbench/sheet-external-link-refresh.ts'

const blockers = new WeakMap<OfficeStudio, Map<string, readonly (() => boolean)[]>>()
function instanceBlockers(api: OfficeStudio): Map<string, readonly (() => boolean)[]> {
  const owner = api.authority
  let entries = blockers.get(owner)
  if (!entries) { entries = shallowReactive(new Map()); blockers.set(owner, entries) }
  return entries
}
/** Editors retain their IME/draft/modal state; background refresh waits rather
 * than committing or replacing a view while the user is composing input. */
export function registerExternalLinkRefreshGuard(api: OfficeStudio, unitId: string, blocked: () => boolean): Disposable {
  const entries = instanceBlockers(api)
  entries.set(unitId, [...entries.get(unitId) ?? [], blocked])
  return { dispose() {
    const remaining = entries.get(unitId)?.filter(entry => entry !== blocked)
    if (remaining?.length) entries.set(unitId, remaining); else entries.delete(unitId)
  } }
}

export function registerWorkbookExternalLinkRefresh(api: OfficeStudio, busy: (unitId: string) => boolean, intervalMs?: number): Disposable {
  const target = (unitId: string): ExternalLinkRefreshTarget | undefined => {
    const owner = api.workbookExternalLinkSourceResolver, model = api.getWorkbookModel(unitId)
    if (!owner || !model || api.isReadOnly || model.externalLinks?.updateMode !== 'always' || !canNativeWorkbookStructure(model)) return
    if (instanceBlockers(api).get(unitId)?.some(blocked => blocked())) return
    const userId = api.currentUserId
    if (!model.sheets.some(sheet => canViewWorksheetProtection(sheet, userId))) return
    try { api.assertContentReadAllowed(unitId) } catch { return }
    const sources = model.externalLinks.links.map(link => link.opaqueXml === undefined ? workbookExternalLinkTarget(link) : null)
    if (!sources.some(Boolean)) return
    return { unitId, owner, key: JSON.stringify([userId, api.getWorkbookProtectionPermissionGeneration(unitId), sources]) }
  }
  const refresh = new WorkbookExternalLinkRefresh({ busy,
    async refresh(expected, signal) {
      const current = () => {
        signal.throwIfAborted()
        const next = !api.isDisposed && target(expected.unitId)
        if (!next || next.key !== expected.key || next.owner !== expected.owner) throw new Error('外部链接的自动更新设置或授权已改变。')
      }
      current()
      return await api.executeCommand<ExternalWorkbookLinkCommandInput, boolean>(WORKBOOK_EXTERNAL_LINK_COMMANDS.change,
        bindWorkbookCommandGuard(bindExternalWorkbookLinkRuntime<ExternalWorkbookLinkCommandInput>({ unitId: expected.unitId, kind: 'refreshResolved',
          expectedRevision: api.getWorkbookRevision(expected.unitId) }, { signal }), current))
    },
    state: state => api.publishObserverEvent('WorkbookExternalLinkRefreshChanged', () => state),
  }, intervalMs)
  const synchronize = () => {
    if (api.isDisposed) { refresh.dispose(); return }
    refresh.synchronize(api.getWorkbookIds().flatMap(unitId => { const value = target(unitId); return value ? [value] : [] }))
  }
  const stop = watchEffect(synchronize, { flush: 'sync' })
  const permissions = api.events.addEvent('ContentReadPermissionChanged', synchronize)
  return { dispose() { stop(); permissions.dispose(); refresh.dispose() } }
}
