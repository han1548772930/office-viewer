import type { SlicerModel } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'
import type { SlicerPresentationPatch } from './slicer-engine.ts'
import { buildPanelSlicerGeometryPatch, createSlicerPanelEditDraft, type SlicerPanelEditDraft } from './slicer-settings-panel-state.ts'
import { canConfigurePanelSlicer, SlicerPanelError, type SlicerPanelTarget } from './slicer-panel-state.ts'
import { captureSlicerPanelOwner, readSlicerPanelControl, readSlicerPanelRetainedCache, slicerPanelOwnerContext, slicerPanelOwnerCurrent, type SlicerPanelOwner, type SlicerPanelHost } from './slicer-panel-owner.ts'
import { normalizeTimelineLevel, toTimelinePublicLevel } from './timeline-date-filter.ts'
import { assertTimelineSettingsAvailable, normalizeTimelineSettingsPatch, readTimelineSettings, type SheetTimelineSettings } from './timeline-settings.ts'
import { SLICER_PUBLIC_COMMANDS } from './slicer-public-info.ts'

export interface TimelineSettingsPanelSnapshot {
  owner: SlicerPanelOwner; timelineId: string; cacheId?: string; settings: SheetTimelineSettings
}
export type TimelinePanelGeometryPatch = Pick<SlicerPresentationPatch, 'layout' | 'anchorType' | 'keepRatio' | 'lockedPosition'>

/** Public numeric grains are adapted once into the local view draft; optional author keys stay optional. */
export function createTimelinePanelEditDraft(model: SlicerModel, settings: SheetTimelineSettings): SlicerPanelEditDraft {
  if (model.type !== 'timeline') throw new SlicerPanelError('INVALID_TIMELINE_TYPE', '请选择时间线设置。')
  return cloneModel({ ...createSlicerPanelEditDraft(model), name: settings.name,
    level: normalizeTimelineLevel(settings.level), selectionLevel: normalizeTimelineLevel(settings.selectionLevel),
    caption: settings.caption ?? settings.name, captionFromName: settings.caption === undefined })
}

export function readPanelTimelineSettings(host: SlicerPanelHost, target: SlicerPanelTarget, timelineId: string): TimelineSettingsPanelSnapshot {
  const owner = captureSlicerPanelOwner(host, target), { workbook, view } = readSlicerPanelControl(owner, timelineId, 'timeline', false)
  const settings = readTimelineSettings(view), cacheId = readSlicerPanelRetainedCache(workbook, view)?.id
  owner.assertCurrent()
  return { owner, timelineId, cacheId, settings: cloneModel(settings) }
}

export function buildPanelTimelineSettingsPatch(current: SlicerPanelEditDraft, original: SlicerPanelEditDraft): Partial<SheetTimelineSettings> {
  const patch: Partial<SheetTimelineSettings> = {}
  for (const key of ['name', 'style', 'scrollPosition', 'showHeader', 'showSelectionLabel', 'showTimeLevel', 'showHorizontalScrollbar'] as const) {
    if (!equivalentModelData(current[key], original[key])) Object.assign(patch, { [key]: current[key] })
  }
  for (const key of ['level', 'selectionLevel'] as const) {
    if (!equivalentModelData(current[key], original[key])) Object.assign(patch, { [key]: toTimelinePublicLevel(normalizeTimelineLevel(current[key])) })
  }
  const caption = current.captionFromName ? undefined : current.caption, prior = original.captionFromName ? undefined : original.caption
  if (!equivalentModelData(caption, prior)) Object.assign(patch, { caption })
  return patch
}

export function buildPanelTimelineGeometryPatch(current: SlicerPanelEditDraft, original: SlicerPanelEditDraft): TimelinePanelGeometryPatch {
  const patch: TimelinePanelGeometryPatch = buildPanelSlicerGeometryPatch(current, original)
  if (!equivalentModelData(current.lockedPosition, original.lockedPosition)) patch.lockedPosition = current.lockedPosition
  return patch
}

export function timelineSettingsPanelCurrent(snapshot: TimelineSettingsPanelSnapshot, published = false): boolean {
  if (!slicerPanelOwnerCurrent(snapshot.owner, published)) return false
  try {
    const workbook = snapshot.owner.getWorkbook(), view = workbook.slicers?.find(view => view.id === snapshot.timelineId && view.type === 'timeline' && view.hostSheetId === snapshot.owner.sheetId)
    return Boolean(view && readSlicerPanelRetainedCache(workbook, view)?.id === snapshot.cacheId)
  } catch { return false }
}

export function timelineSettingsPanelDraftError(snapshot: TimelineSettingsPanelSnapshot, current: SlicerPanelEditDraft, original: SlicerPanelEditDraft): string | undefined {
  try {
    normalizeTimelineSettingsPatch({ name: current.name, level: current.level, selectionLevel: current.selectionLevel,
      caption: current.captionFromName ? undefined : current.caption, scrollPosition: current.scrollPosition,
      showHeader: current.showHeader, showSelectionLabel: current.showSelectionLabel, showTimeLevel: current.showTimeLevel,
      showHorizontalScrollbar: current.showHorizontalScrollbar })
    const workbook = snapshot.owner.getWorkbook(), model = workbook?.slicers?.find(view => view.id === snapshot.timelineId)
    if (!workbook || !model) return '所选时间线已删除，请重新选择。'
    assertTimelineSettingsAvailable(workbook, model, normalizeTimelineSettingsPatch(buildPanelTimelineSettingsPatch(current, original)))
    return undefined
  } catch (failure) { return failure instanceof Error ? failure.message : String(failure) }
}

/** Shared filtering is not a view setting. Mixed drawing edits remain one content transaction. */
export async function applyPanelTimelineSettings(snapshot: TimelineSettingsPanelSnapshot, input: Partial<SheetTimelineSettings>,
  geometry: TimelinePanelGeometryPatch = {}, isCurrent: () => boolean = () => true): Promise<boolean> {
  const current = () => isCurrent() && timelineSettingsPanelCurrent(snapshot)
  if (!current()) throw new SlicerPanelError('STALE_TIMELINE_SETTINGS', '时间线设置已过期，请重新读取后再保存。')
  const { owner } = snapshot
  if (!canConfigurePanelSlicer(owner.host, owner.target, snapshot.timelineId)) return false
  const { workbook, view } = readSlicerPanelControl(owner, snapshot.timelineId, 'timeline', false)
  const normalized = normalizeTimelineSettingsPatch(input)
  assertTimelineSettingsAvailable(workbook, view, normalized)
  const context = { ...slicerPanelOwnerContext(owner), unitId: owner.unitId, hostSheetId: owner.sheetId, slicerId: snapshot.timelineId }
  if (Object.keys(geometry).length) return owner.execute({ id: 'sheet.command.update-slicer-presentation',
    input: { ...context, patch: { ...normalized, ...cloneModel(geometry) } } }, isCurrent)
  const patch: Partial<SheetTimelineSettings> = { ...input }
  for (const key of ['level', 'selectionLevel'] as const) if (Object.hasOwn(normalized, key)) {
    Object.assign(patch, { [key]: toTimelinePublicLevel(normalizeTimelineLevel(normalized[key])) })
  }
  return owner.execute({ id: SLICER_PUBLIC_COMMANDS.timelineSettings, input: { ...context, patch } }, isCurrent)
}
