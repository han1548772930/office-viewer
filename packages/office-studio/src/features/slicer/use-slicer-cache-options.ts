import { computed, onScopeDispose, ref, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import type { SheetSlicerCacheOptions } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import type { PivotTablePanelHostContext } from '../pivot/services/pivot-table-panel-host.ts'
import { canConfigurePanelSlicer } from './slicer-panel-state.ts'
import type { SlicerPanelOwner } from './slicer-panel-owner.ts'
import { applyPanelSlicerCacheOptions, buildPanelSlicerCacheOptionsPatch, readPanelSlicerCacheOptions,
  setPanelSlicerCacheOption, slicerCacheOptionsPanelCurrent, type SlicerCacheOptionsPanelSnapshot } from './slicer-cache-options-panel-state.ts'

export interface SlicerCacheOptionsControllerOptions {
  studio?: OfficeStudio; host?: PivotTablePanelHostContext; workbookId: string; sheetId: string; slicerId: string; open: boolean
  close: (owner: SlicerPanelOwner | undefined) => void; changed: (slicerId: string) => void
}
/** One UI lease owns the draft and cancellation; content/history stay in its host. */
export function useSlicerCacheOptions(options: SlicerCacheOptionsControllerOptions) {
  const snapshot = shallowRef<SlicerCacheOptionsPanelSnapshot>(), draft = ref<SheetSlicerCacheOptions>({}), busy = ref(false), error = ref('')
  const version = ref(0)
  let generation = 0, busyGeneration = 0, stopped = false, publishing: SlicerCacheOptionsPanelSnapshot | undefined
  const host = () => { const value = options.host ?? options.studio; if (!value) throw new Error('切片器工作台宿主不可用。'); return value }
  const sameHost = (captured: SlicerCacheOptionsPanelSnapshot) => !stopped && options.open && host() === captured.owner.host
    && options.workbookId === captured.owner.unitId && options.sheetId === captured.owner.sheetId && options.slicerId === captured.slicerId
    && captured.owner.sameTarget()
  const stale = computed(() => { version.value; return Boolean(snapshot.value && (!sameHost(snapshot.value)
    || !slicerCacheOptionsPanelCurrent(snapshot.value, publishing === snapshot.value))) })
  const dirty = computed(() => Boolean(snapshot.value && Object.keys(buildPanelSlicerCacheOptionsPatch(draft.value, snapshot.value.options)).length))
  const canConfigure = computed(() => { version.value; return Boolean(snapshot.value && !stale.value
    && canConfigurePanelSlicer(host(), { workbookId: options.workbookId, sheetId: options.sheetId }, options.slicerId)) })
  function read(): void {
    if (!options.open || stopped || busy.value) return
    snapshot.value?.owner.revoke(); error.value = ''
    try { const value = readPanelSlicerCacheOptions(host(), { workbookId: options.workbookId, sheetId: options.sheetId }, options.slicerId)
      snapshot.value = value; draft.value = cloneModel(value.options)
    } catch (failure) { snapshot.value = undefined; error.value = failure instanceof Error ? failure.message : String(failure) }
  }
  function changedContent(): void {
    version.value++
    if (publishing && !publishing.owner.current(true)) publishing.owner.cancelPending()
    if (options.open && !busy.value && !dirty.value) read()
  }
  watch(() => options.studio, (studio, _old, cleanup) => {
    if (!studio) return
    const subscriptions = [studio.events.addEvent('CommandExecuted', event => { if (event.unitId === options.workbookId) changedContent() }),
      studio.events.addEvent('Undo', event => { if (event.unitId === options.workbookId) changedContent() }),
      studio.events.addEvent('Redo', event => { if (event.unitId === options.workbookId) changedContent() }),
      studio.events.addEvent('WorkbookDisposed', event => { if (event.workbookId === options.workbookId) changedContent() })]
    cleanup(() => subscriptions.forEach(subscription => subscription.dispose()))
  }, { immediate: true })
  watch([() => options.open, () => options.studio, () => options.host, () => options.workbookId, () => options.sheetId, () => options.slicerId], () => {
    snapshot.value?.owner.cancelPending(); generation++; busyGeneration++; busy.value = false; publishing = undefined
    snapshot.value = undefined; draft.value = {}; error.value = ''; read()
  }, { immediate: true, flush: 'sync' })
  watch(() => options.studio?.editor.workbook.model ?? options.host?.standalone()?.read(), changedContent, { deep: true, flush: 'sync' })
  watch(stale, value => { if (value && busy.value) { publishing?.owner.cancelPending(); generation++; busyGeneration++; busy.value = false; publishing = undefined } }, { flush: 'sync' })
  function set(key: keyof SheetSlicerCacheOptions, value: unknown): void {
    if (busy.value || !canConfigure.value) return
    try { draft.value = setPanelSlicerCacheOption(draft.value, key, value); error.value = '' }
    catch (failure) { error.value = failure instanceof Error ? failure.message : String(failure) }
  }
  function reset(): void { if (!busy.value && canConfigure.value) { draft.value = {}; error.value = '' } }
  function close(): void {
    const owner = snapshot.value?.owner
    owner?.cancelPending(); generation++; busyGeneration++; busy.value = false; publishing = undefined; options.close(owner)
  }
  async function apply(): Promise<boolean> {
    const current = snapshot.value
    if (!current || busy.value || !canConfigure.value || !dirty.value) return false
    const request = generation, token = ++busyGeneration, patch = buildPanelSlicerCacheOptionsPatch(draft.value, current.options)
    busy.value = true; error.value = ''; publishing = current
    try {
      const accepted = await applyPanelSlicerCacheOptions(current, patch, () => request === generation && sameHost(current))
      if (request !== generation || !sameHost(current) || !slicerCacheOptionsPanelCurrent(current, true)) return false
      if (!accepted) { error.value = '排序设置未提交，当前草稿已保留。'; return false }
      options.changed(current.slicerId)
      if (request === generation && sameHost(current) && slicerCacheOptionsPanelCurrent(current, true)) close()
      return true
    } catch (failure) { if (request === generation && sameHost(current)) error.value = failure instanceof Error ? failure.message : String(failure); return false }
    finally { if (publishing === current) { publishing = undefined; version.value++ }; if (!stopped && token === busyGeneration) busy.value = false }
  }
  onScopeDispose(() => { stopped = true; generation++; busyGeneration++; snapshot.value?.owner.revoke() })
  return { snapshot, draft, busy, error, stale, dirty, canConfigure, read, set, reset, apply, close }
}
