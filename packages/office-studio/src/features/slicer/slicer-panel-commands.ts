import type { PivotRecordSelection, SheetSlicerCacheOptions, SheetSlicerConnections, SlicerModel, SlicerTimelineRange, WorkbookModel } from '../../domain/model.ts'
import type { ITimelineDateCondition, ITimelineRange } from '../../domain/timeline-filters.ts'
import type { PivotChartCommandContext } from '../pivot/services/pivot-chart-api-types.ts'
import { clearSlicerFilter, createSlicer, patchSlicerSettings, removeSlicer, setSlicerConnections, setSlicerItems,
  setSlicerItemStates, setSlicerRecordSelection, setSlicerTimelineRange, updateSlicerPresentation,
  type SlicerCreateInput, type SlicerPresentationInputPatch } from './slicer-engine.ts'
import { getSlicerConnectionReports, planSlicerConnections } from './slicer-connections.ts'
import { assertSlicerFilterPermission, assertSlicerSourceReadPermission, assertSlicerViewPermission } from './slicer-permissions.ts'
import { createSheetSlicerFromInfo, updateSheetSlicerFromInfo } from './slicer-public-control.ts'
import { sheetSlicerPlacementPatch, SLICER_PUBLIC_COMMANDS, type ISheetSlicerInfo, type ISheetTimelineInfo, type SheetSlicerPlacement } from './slicer-public-info.ts'
import type { SheetSlicerSettings } from './slicer-settings.ts'
import { patchSlicerCacheOptions } from './slicer-cache-options.ts'
import { patchTimelineSettings, type TimelineSettingsInputPatch } from './timeline-settings.ts'
import { setTimelineDateCondition, setTimelineDateRange } from './timeline-filter.ts'

type SlicerCommand<Id extends string, Payload extends object = Record<never, never>> = {
  id: Id; input: PivotChartCommandContext & { unitId: string; slicerId: string; hostSheetId?: string } & Payload
}
export type SlicerPanelCommand =
  | SlicerCommand<typeof SLICER_PUBLIC_COMMANDS.insert, { hostSheetId: string; workbenchSheetId?: string; info: ISheetSlicerInfo }>
  | SlicerCommand<typeof SLICER_PUBLIC_COMMANDS.insertTimeline, { hostSheetId: string; workbenchSheetId?: string; info: ISheetTimelineInfo }>
  | SlicerCommand<typeof SLICER_PUBLIC_COMMANDS.update, { info: ISheetSlicerInfo }>
  | SlicerCommand<typeof SLICER_PUBLIC_COMMANDS.updateTimeline, { info: ISheetTimelineInfo }>
  | SlicerCommand<typeof SLICER_PUBLIC_COMMANDS.timelineSettings, { patch: TimelineSettingsInputPatch }>
  | SlicerCommand<typeof SLICER_PUBLIC_COMMANDS.dateRange, { range: ITimelineRange | undefined }>
  | SlicerCommand<typeof SLICER_PUBLIC_COMMANDS.dateCondition, { condition: ITimelineDateCondition | undefined }>
  | SlicerCommand<typeof SLICER_PUBLIC_COMMANDS.placement, { placement: SheetSlicerPlacement }>
  | SlicerCommand<'sheet.command.add-slicer', { slicer: SlicerCreateInput }>
  | SlicerCommand<'sheet.command.set-slicer-connections', { connections: SheetSlicerConnections }>
  | SlicerCommand<'sheet.command.set-slicer-items', { selectedItems: string[] | null }>
  | SlicerCommand<'sheet.command.set-slicer-item-states', { checkedItems: string[]; partialItems: string[] }>
  | SlicerCommand<'sheet.command.set-slicer-record-selection', { selection: PivotRecordSelection | null }>
  | SlicerCommand<'sheet.command.set-timeline-range', { range: SlicerTimelineRange | null }>
  | SlicerCommand<'sheet.command.update-slicer-presentation', { patch: SlicerPresentationInputPatch }>
  | SlicerCommand<'sheet.command.update-slicer-settings', { patch: Partial<SheetSlicerSettings> }>
  | SlicerCommand<'sheet.command.patch-slicer-cache-options', { patch: Partial<SheetSlicerCacheOptions> }>
  | SlicerCommand<'sheet.command.clear-slicer-filter' | 'sheet.command.remove-slicer'>

const commandIds: ReadonlySet<string> = new Set([...Object.values(SLICER_PUBLIC_COMMANDS), 'sheet.command.add-slicer',
  'sheet.command.set-slicer-connections', 'sheet.command.set-slicer-items', 'sheet.command.set-slicer-item-states',
  'sheet.command.set-slicer-record-selection', 'sheet.command.set-timeline-range', 'sheet.command.update-slicer-presentation',
  'sheet.command.update-slicer-settings', 'sheet.command.patch-slicer-cache-options', 'sheet.command.clear-slicer-filter', 'sheet.command.remove-slicer'])
export function isSlicerPanelCommand(command: { id: string }): command is SlicerPanelCommand { return commandIds.has(command.id) }
/** These legacy Studio commands return content change; the remaining Slicer
 * commands return acceptance, including true for a valid unchanged setting. */
export function slicerPanelCommandReturnsContentChange(command: { id: string }): boolean {
  return ['sheet.command.add-slicer', 'sheet.command.set-slicer-items', 'sheet.command.set-timeline-range',
    'sheet.command.clear-slicer-filter', 'sheet.command.remove-slicer'].includes(command.id)
}
function requireControl(workbook: WorkbookModel, id: string): SlicerModel {
  const control = workbook.slicers?.find(control => control.id === id)
  if (!control) throw new Error('切片器或时间线已被删除。')
  return control
}
export function slicerPanelCommandChangesFilter(command: { id: string }): boolean {
  return ['sheet.command.add-slicer', SLICER_PUBLIC_COMMANDS.insert, SLICER_PUBLIC_COMMANDS.insertTimeline,
    'sheet.command.set-slicer-connections', 'sheet.command.set-slicer-items', 'sheet.command.set-slicer-item-states',
    'sheet.command.set-slicer-record-selection', 'sheet.command.set-timeline-range', 'sheet.command.clear-slicer-filter',
    SLICER_PUBLIC_COMMANDS.dateRange, SLICER_PUBLIC_COMMANDS.dateCondition].includes(command.id)
}
/** Canonical model mutations run only on the detached transaction candidate. */
export function applySlicerPanelCommand(workbook: WorkbookModel, command: SlicerPanelCommand, userId: string): void {
  if (command.input.unitId !== workbook.id) throw new TypeError('切片器命令所属工作簿不匹配。')
  if (command.id === SLICER_PUBLIC_COMMANDS.insert || command.id === SLICER_PUBLIC_COMMANDS.insertTimeline) {
    if (workbook.slicers?.some(control => control.id === command.input.slicerId)) throw new TypeError('切片器标识已存在。')
    const view = createSheetSlicerFromInfo(workbook, command.input.hostSheetId, command.input.slicerId,
      command.id === SLICER_PUBLIC_COMMANDS.insert ? 'slicer' : 'timeline', command.input.info)
    assertSlicerFilterPermission(workbook, view, userId)
    return
  }
  if (command.id === 'sheet.command.add-slicer') {
    const view = createSlicer(workbook, command.input.slicer)
    assertSlicerFilterPermission(workbook, view, userId)
    return
  }
  const view = requireControl(workbook, command.input.slicerId)
  if (command.input.hostSheetId !== undefined && command.input.hostSheetId !== view.hostSheetId) throw new TypeError('切片器命令宿主工作表不匹配。')
  assertSlicerViewPermission(workbook, view, userId, true)
  if (command.id === 'sheet.command.set-slicer-connections') {
    const plan = planSlicerConnections(workbook, view, command.input.connections)
    assertSlicerFilterPermission(workbook, view, userId, [...plan.reports, ...plan.removedReports])
  } else if (slicerPanelCommandChangesFilter(command)) assertSlicerFilterPermission(workbook, view, userId, getSlicerConnectionReports(workbook, view))
  switch (command.id) {
    case SLICER_PUBLIC_COMMANDS.update: case SLICER_PUBLIC_COMMANDS.updateTimeline:
      if (view.type !== (command.id === SLICER_PUBLIC_COMMANDS.update ? 'slicer' : 'timeline')) throw new TypeError('切片器与时间线的信息命令不匹配。')
      updateSheetSlicerFromInfo(workbook, view, command.input.info); break
    case SLICER_PUBLIC_COMMANDS.timelineSettings: patchTimelineSettings(workbook, view, command.input.patch); break
    case SLICER_PUBLIC_COMMANDS.dateRange: setTimelineDateRange(workbook, view, command.input.range); break
    case SLICER_PUBLIC_COMMANDS.dateCondition: setTimelineDateCondition(workbook, view, command.input.condition); break
    case SLICER_PUBLIC_COMMANDS.placement: updateSlicerPresentation(view, sheetSlicerPlacementPatch(workbook, view, command.input.placement), workbook); break
    case 'sheet.command.set-slicer-connections': setSlicerConnections(workbook, view, command.input.connections); break
    case 'sheet.command.set-slicer-items': setSlicerItems(workbook, view, command.input.selectedItems); break
    case 'sheet.command.set-slicer-item-states': setSlicerItemStates(workbook, view, command.input.checkedItems, command.input.partialItems); break
    case 'sheet.command.set-slicer-record-selection': setSlicerRecordSelection(workbook, view, command.input.selection); break
    case 'sheet.command.set-timeline-range': setSlicerTimelineRange(workbook, view, command.input.range); break
    case 'sheet.command.update-slicer-presentation': updateSlicerPresentation(view, command.input.patch, workbook); break
    case 'sheet.command.update-slicer-settings': patchSlicerSettings(workbook, view, command.input.patch); break
    case 'sheet.command.patch-slicer-cache-options': patchSlicerCacheOptions(workbook, view, command.input.patch); break
    case 'sheet.command.clear-slicer-filter': clearSlicerFilter(workbook, view); break
    case 'sheet.command.remove-slicer': removeSlicer(workbook, view.id); break
  }
  const updated = workbook.slicers?.find(control => control.id === view.id)
  if (updated) {
    assertSlicerViewPermission(workbook, updated, userId, true)
    if (slicerPanelCommandChangesFilter(command) || command.id === SLICER_PUBLIC_COMMANDS.update || command.id === SLICER_PUBLIC_COMMANDS.updateTimeline) {
      assertSlicerSourceReadPermission(workbook, updated, userId)
    }
  }
}
