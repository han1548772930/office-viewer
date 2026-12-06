import { ref, shallowReactive, watch } from 'vue'
import type { Disposable } from './events.ts'
import type { OfficeStudio } from './office-studio.ts'
import { officePluginsFor, type OfficeServiceKey } from './office-plugins.ts'
import { randomId } from './model-utils.ts'

interface SheetFormulaReferenceSourceGrant {
  readonly id: string
  readonly studio: OfficeStudio
  readonly unitId: string
  readonly destinationId: string
  assertCurrent(): void
  onInvalidated(callback: () => void): Disposable
}
interface GrantedFormulaSources {
  grants: Map<string, SheetFormulaReferenceSourceGrant>
  registration?: Disposable
}
const GRANTED_FORMULA_SOURCES = Symbol('office.granted-formula-sources') as OfficeServiceKey<GrantedFormulaSources>

/** Authorize the destination workbook to pick a source through its read-only worksheet view.
 * The caller owns both studios. A grant is scoped to the two open workbook lifetimes and the current principal. */
export function shareSheetFormulaReferenceSource(source: OfficeStudio, sourceUnitId: string,
  destination: OfficeStudio, destinationUnitId: string): Disposable {
  if (source.authority === destination.authority || source.isDisposed || destination.isDisposed) throw new TypeError('请选择两个可用的独立工作台。')
  const userId = source.currentUserId
  const sourceGeneration = source.editor.history.captureSavepoint(sourceUnitId).generation
  const destinationGeneration = destination.editor.history.captureSavepoint(destinationUnitId).generation
  const assertLifetime = () => {
    if (source.isDisposed || destination.isDisposed || source.currentUserId !== userId || destination.currentUserId !== userId
      || !source.getWorkbookModel(sourceUnitId) || !destination.getWorkbookModel(destinationUnitId)
      || source.editor.history.captureSavepoint(sourceUnitId).generation !== sourceGeneration
      || destination.editor.history.captureSavepoint(destinationUnitId).generation !== destinationGeneration) {
      throw new Error('共享引用的用户或工作簿已改变。')
    }
  }
  const assertPermissions = () => {
    assertLifetime()
    source.assertContentReadAllowed(sourceUnitId); source.assertCanCopyContent(sourceUnitId)
    destination.assertContentReadAllowed(destinationUnitId); destination.assertContentEditAllowed(destinationUnitId)
    assertLifetime()
  }
  assertPermissions()
  const registry = officePluginsFor(destination)
  let state = registry.findService(GRANTED_FORMULA_SOURCES)
  if (!state) {
    state = { grants: shallowReactive(new Map()) }
    state.registration = registry.provideService(GRANTED_FORMULA_SOURCES, state)
  }
  const { grants } = state
  if ([...grants.values()].some(grant => grant.studio === source && grant.unitId === sourceUnitId && grant.destinationId === destinationUnitId)) {
    throw new Error('此工作簿已经共享给当前目标。')
  }
  const id = randomId('shared-workbook'), epoch = ref(0), observers = new Set<() => void>()
  const notify = () => { for (const observer of [...observers]) observer() }
  const grant: SheetFormulaReferenceSourceGrant = {
    id, studio: source, unitId: sourceUnitId, destinationId: destinationUnitId,
    assertCurrent: () => {
      void epoch.value
      if (grants.get(id) !== grant) throw new Error('共享的工作簿引用授权已撤回。')
      assertPermissions()
      if (grants.get(id) !== grant) throw new Error('共享的工作簿引用授权已撤回。')
    },
    onInvalidated: callback => { observers.add(callback); return { dispose: () => observers.delete(callback) } },
  }
  const listeners: Disposable[] = []
  const dispose = () => {
    if (!grants.delete(id)) return
    for (const listener of listeners) listener.dispose()
    if (!grants.size) state.registration?.dispose()
    try { notify() } finally { observers.clear() }
  }
  const watchOwner = (studio: OfficeStudio, unitId: string) => {
    const changed = () => { epoch.value++; notify() }
    const stopPrincipal = watch(() => studio.currentUserId, () => dispose(), { flush: 'sync' })
    listeners.push({ dispose: stopPrincipal })
    listeners.push(studio.events.addEvent('WorkbookDisposed', event => { if (event.workbookId === unitId) dispose() }),
      studio.events.addEvent('LifeCycleChanged', event => { if (event.stage === 'disposed') dispose() }),
      studio.events.addEvent('ContentChanged', event => { if (event.kind === 'workbook' && event.unitId === unitId) changed() }),
      studio.events.addEvent('ContentReadPermissionChanged', event => { if (event.unitId === unitId) changed() }),
      studio.events.addEvent('WorkbookOutputPermissionsChanged', event => { if (event.workbookId === unitId) changed() }))
  }
  watchOwner(source, sourceUnitId); watchOwner(destination, destinationUnitId)
  grants.set(id, grant)
  return { dispose }
}

export function grantedSheetFormulaReferenceSources(destination: OfficeStudio, destinationId: string): SheetFormulaReferenceSourceGrant[] {
  const grants = officePluginsFor(destination).findService(GRANTED_FORMULA_SOURCES)?.grants
  return [...(grants?.values() ?? [])].filter(grant => {
    if (grant.destinationId !== destinationId) return false
    try { grant.assertCurrent(); return true } catch { return false }
  })
}
