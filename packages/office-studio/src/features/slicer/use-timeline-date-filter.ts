import { computed, nextTick, onScopeDispose, ref, shallowRef, watch } from 'vue'
import type { OfficeStudio } from '../../api/office-studio.ts'
import { cloneModel } from '../../domain/serialization.ts'
import type { PivotTablePanelHostContext } from '../pivot/services/pivot-table-panel-host.ts'
import { canConfigurePanelSlicer } from './slicer-panel-state.ts'
import type { SlicerPanelOwner } from './slicer-panel-owner.ts'
import { applyPanelTimelineDateFilter, createTimelineDateFilterDraft, fillTimelinePanelSourceDays, readPanelTimelineDateBounds,
  readPanelTimelineDateFilter, timelinePanelConditionBetween, timelinePanelDateFilterDirty, timelinePanelDateFilterError, timelineRangePanelCurrent,
  type TimelineDateFilterDraft, type TimelinePanelDateBounds, type TimelineRangePanelSnapshot } from './timeline-range-panel-state.ts'

export interface TimelineDateFilterControllerOptions {
  studio?: OfficeStudio; host?: PivotTablePanelHostContext; workbookId: string; sheetId: string; timelineId: string; open: boolean
  close: (owner: SlicerPanelOwner | undefined) => void; changed: (timelineId: string) => void
}
const emptyDraft = (): TimelineDateFilterDraft => ({ mode: 'none', range: {}, condition: { operator: 'equal' } })
/** Retained rules, original typed date bounds and edits have separate leases. */
export function useTimelineDateFilter(options: TimelineDateFilterControllerOptions) {
  const snapshot = shallowRef<TimelineRangePanelSnapshot>(), draft = ref<TimelineDateFilterDraft>(emptyDraft())
  const bounds = shallowRef<TimelinePanelDateBounds>(), boundsLoading = ref(false), boundsError = ref(''), error = ref(''), busy = ref(false), composing = ref(false)
  const version = ref(0), readSession = ref(0)
  // Partial date text belongs to the mounted operand, even when its last
  // parseable value happens to equal the saved rule.
  const invalidInputs = ref(new Set<string>())
  function inputValidity(key: string, valid: boolean): void {
    const { mode, condition } = draft.value
    if (mode === 'range' ? key !== 'start' && key !== 'end'
      : mode !== 'condition' || key !== 'first' && !(key === 'second' && timelinePanelConditionBetween(condition.operator))) return
    if (valid) invalidInputs.value.delete(key)
    else invalidInputs.value.add(key)
  }
  let generation = 0, boundsGeneration = 0, busyGeneration = 0, compositionGeneration = 0, stopped = false,
    publishing: TimelineRangePanelSnapshot | undefined, boundsController: AbortController | undefined
  const host = () => { const value = options.host ?? options.studio; if (!value) throw new Error('时间线工作台宿主不可用。'); return value }
  const sameHost = (captured: TimelineRangePanelSnapshot) => !stopped && options.open && host() === captured.owner.host
    && options.workbookId === captured.owner.unitId && options.sheetId === captured.owner.sheetId && options.timelineId === captured.timelineId
    && captured.owner.sameTarget()
  const stale = computed(() => { version.value; return Boolean(snapshot.value && (!sameHost(snapshot.value)
    || !timelineRangePanelCurrent(snapshot.value, publishing === snapshot.value))) })
  const dirty = computed(() => Boolean(snapshot.value && (invalidInputs.value.size || timelinePanelDateFilterDirty(draft.value, snapshot.value.state))))
  const validation = computed(() => timelinePanelDateFilterError(draft.value))
  const canConfigure = computed(() => { version.value; return Boolean(snapshot.value && !stale.value
    && canConfigurePanelSlicer(host(), { workbookId: options.workbookId, sheetId: options.sheetId }, options.timelineId)) })
  const hasDateBounds = computed(() => bounds.value?.minDate !== undefined && bounds.value.maxDate !== undefined)
  const canApply = computed(() => canConfigure.value && !busy.value && !composing.value && dirty.value && !invalidInputs.value.size && !validation.value
    && (draft.value.mode === 'none' || !boundsLoading.value && hasDateBounds.value && !boundsError.value))
  async function queryBounds(current: TimelineRangePanelSnapshot): Promise<void> {
    boundsController?.abort(); const controller = new AbortController(); boundsController = controller
    const request = ++boundsGeneration
    bounds.value = undefined; boundsError.value = ''; boundsLoading.value = true
    const ownsRequest = () => !stopped && request === boundsGeneration && snapshot.value === current && boundsController === controller
    const active = () => ownsRequest() && !controller.signal.aborted && sameHost(current) && timelineRangePanelCurrent(current)
    try { const value = await readPanelTimelineDateBounds(current, active, controller.signal); if (active()) bounds.value = value }
    catch (failure) { if (active()) boundsError.value = failure instanceof Error ? failure.message : String(failure) }
    finally {
      // A user switch can invalidate the owner without a reactive model update.
      // Only the latest request can retire the spinner or refresh that owner.
      if (ownsRequest()) { boundsLoading.value = false; version.value++ }
      if (boundsController === controller) boundsController = undefined
    }
  }
  function read(): void {
    if (!options.open || stopped || busy.value || composing.value) return
    snapshot.value?.owner.revoke(); boundsController?.abort(); generation++; boundsGeneration++; publishing = undefined
    invalidInputs.value.clear(); error.value = ''; boundsError.value = ''; bounds.value = undefined
    try {
      const value = readPanelTimelineDateFilter(host(), { workbookId: options.workbookId, sheetId: options.sheetId }, options.timelineId)
      snapshot.value = value; draft.value = createTimelineDateFilterDraft(value); readSession.value++; void queryBounds(value)
    } catch (failure) { snapshot.value = undefined; boundsLoading.value = false; error.value = failure instanceof Error ? failure.message : String(failure) }
  }
  function changedContent(): void {
    version.value++
    if (publishing && !publishing.owner.current(true)) publishing.owner.cancelPending()
    if (options.open && !busy.value && !dirty.value && !composing.value) read()
  }
  watch(() => options.studio, (studio, _old, cleanup) => {
    if (!studio) return
    const subscriptions = [studio.events.addEvent('CommandExecuted', event => { if (event.unitId === options.workbookId) changedContent() }),
      studio.events.addEvent('Undo', event => { if (event.unitId === options.workbookId) changedContent() }),
      studio.events.addEvent('Redo', event => { if (event.unitId === options.workbookId) changedContent() }),
      studio.events.addEvent('WorkbookDisposed', event => { if (event.workbookId === options.workbookId) changedContent() })]
    cleanup(() => subscriptions.forEach(subscription => subscription.dispose()))
  }, { immediate: true })
  watch([() => options.open, () => options.studio, () => options.host, () => options.workbookId, () => options.sheetId, () => options.timelineId], () => {
    snapshot.value?.owner.cancelPending(); boundsController?.abort(); generation++; boundsGeneration++; busyGeneration++; compositionGeneration++
    invalidInputs.value.clear(); busy.value = false; boundsLoading.value = false; composing.value = false; publishing = undefined; snapshot.value = undefined; draft.value = emptyDraft(); read()
  }, { immediate: true, flush: 'sync' })
  watch(() => options.studio?.editor.workbook.model ?? options.host?.standalone()?.read(), changedContent, { deep: true, flush: 'sync' })
  watch(stale, value => {
    if (!value) return
    boundsController?.abort(); boundsGeneration++; boundsLoading.value = false
    if (busy.value) { publishing?.owner.cancelPending(); generation++; busyGeneration++; busy.value = false; publishing = undefined }
  }, { flush: 'sync' })
  function edit(action: () => void): void { if (!busy.value && !composing.value && canConfigure.value) { error.value = ''; action() } }
  function editInput(action: () => void): void { if (!busy.value && (canConfigure.value || composing.value)) { error.value = ''; action() } }
  function setMode(value: unknown): void { if (value === 'none' || value === 'range' || value === 'condition') edit(() => { if (draft.value.mode !== value) invalidInputs.value.clear(); draft.value.mode = value }) }
  function setRange(patch: Partial<TimelineDateFilterDraft['range']>): void {
    if (draft.value.mode !== 'range') return
    const action = () => Object.assign(draft.value.range, patch)
    if (Object.hasOwn(patch, 'useWholeDay')) edit(action); else editInput(action)
  }
  function setCondition(patch: Partial<TimelineDateFilterDraft['condition']>): void {
    if (draft.value.mode !== 'condition' || Object.hasOwn(patch, 'second')
      && !timelinePanelConditionBetween(patch.operator ?? draft.value.condition.operator)) return
    const action = () => {
      Object.assign(draft.value.condition, patch)
      if (!timelinePanelConditionBetween(draft.value.condition.operator)) invalidInputs.value.delete('second')
    }
    if (Object.hasOwn(patch, 'operator') || Object.hasOwn(patch, 'useWholeDay')) edit(action); else editInput(action)
  }
  function fillSourceDays(): void { edit(() => { try { if (bounds.value) {
      draft.value = fillTimelinePanelSourceDays(draft.value, bounds.value)
      invalidInputs.value.clear(); readSession.value++
    } }
    catch (failure) { error.value = failure instanceof Error ? failure.message : String(failure) } }) }
  function compositionStart(): void { if (!busy.value && canConfigure.value) { compositionGeneration++; composing.value = true } }
  function compositionEnd(): void {
    const ended = compositionGeneration
    void nextTick(() => { if (!stopped && ended === compositionGeneration) composing.value = false })
  }
  function close(): void {
    if (composing.value) return
    const owner = snapshot.value?.owner
    owner?.cancelPending(); boundsController?.abort(); generation++; boundsGeneration++; busyGeneration++; busy.value = false; boundsLoading.value = false; publishing = undefined; options.close(owner)
  }
  async function apply(): Promise<boolean> {
    const current = snapshot.value
    if (!current || !canApply.value) return false
    const request = generation, token = ++busyGeneration, value = cloneModel(draft.value)
    busy.value = true; error.value = ''; publishing = current
    try {
      const accepted = await applyPanelTimelineDateFilter(current, value, () => request === generation && sameHost(current))
      if (request !== generation || !sameHost(current) || !timelineRangePanelCurrent(current, true)) return false
      if (!accepted) { error.value = '日期筛选未提交，当前输入已保留。'; return false }
      options.changed(current.timelineId)
      if (request === generation && sameHost(current) && timelineRangePanelCurrent(current, true)) close()
      return true
    } catch (failure) { if (request === generation && sameHost(current)) error.value = failure instanceof Error ? failure.message : String(failure); return false }
    finally { if (publishing === current) { publishing = undefined; version.value++ }; if (!stopped && token === busyGeneration) busy.value = false }
  }
  onScopeDispose(() => { stopped = true; generation++; boundsGeneration++; busyGeneration++; boundsController?.abort(); snapshot.value?.owner.revoke() })
  return { snapshot, draft, bounds, boundsLoading, boundsError, busy, error, composing, stale, dirty, validation, canConfigure, hasDateBounds, canApply, readSession,
    read, inputValidity, setMode, setRange, setCondition, fillSourceDays, compositionStart, compositionEnd, apply, close }
}
