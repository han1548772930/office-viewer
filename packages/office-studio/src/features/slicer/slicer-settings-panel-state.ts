import type { SlicerModel } from '../../domain/model.ts'
import { drawingAffineBounds, type DrawingAffineGeometry } from '../../domain/drawing-affine.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'
import { GRID_HEADER_HEIGHT, GRID_HEADER_WIDTH } from '../../rendering/spreadsheet/layout.ts'
import { slicerGeometryWithBounds } from './slicer-drawing.ts'
import type { SlicerPresentationPatch } from './slicer-engine.ts'
import { slicerMemberViewport, slicerWidthForMember } from './slicer-member-viewport.ts'
import { buildPanelSlicerPresentationPatch, canConfigurePanelSlicer, SlicerPanelError, type SlicerPanelTarget } from './slicer-panel-state.ts'
import { captureSlicerPanelOwner, readSlicerPanelControl, readSlicerPanelRetainedCache, slicerPanelOwnerContext, slicerPanelOwnerCurrent, type SlicerPanelOwner, type SlicerPanelHost } from './slicer-panel-owner.ts'
import { assertSlicerSettingsAvailable, normalizeSlicerSettingsPatch, readSlicerSettings, type SheetSlicerSettings } from './slicer-settings.ts'

/** Only text input is normalized; absent optional author settings remain absent. */
export type SlicerPanelEditDraft = SlicerModel & { name: string; caption: string; captionFromName: boolean }
export type SlicerPanelGeometryPatch = Pick<SlicerPresentationPatch, 'layout' | 'drawingGeometry' | 'anchorType' | 'keepRatio'>
export interface SlicerSettingsPanelSnapshot { owner: SlicerPanelOwner; slicerId: string; cacheId?: string; settings: SheetSlicerSettings }

export function createSlicerPanelEditDraft(info: SlicerModel, settings?: SheetSlicerSettings): SlicerPanelEditDraft {
  const name = settings?.name ?? info.name ?? info.caption ?? info.id
  return cloneModel({ ...info, ...(settings ?? {}), name, caption: info.caption ?? info.name ?? '',
    captionFromName: info.caption === undefined,
    ...(info.type === 'slicer' ? { rowHeight: settings?.rowHeight ?? info.rowHeight ?? 24 } : {}) })
}

export function panelSlicerMemberViewport(draft: SlicerPanelEditDraft, total?: number) {
  const frame = draft.drawingGeometry ?? draft.layout
  if (draft.type === 'slicer' && frame) return slicerMemberViewport(draft, frame.width, frame.height, total)
}

function panelSlicerGeometryBounds(geometry: DrawingAffineGeometry) {
  const bounds = drawingAffineBounds(geometry)
  return { ...bounds, left: bounds.left + GRID_HEADER_WIDTH, top: bounds.top + GRID_HEADER_HEIGHT }
}

function geometryWithPendingBounds(geometry: DrawingAffineGeometry, layout: SlicerModel['layout']): DrawingAffineGeometry {
  if (!layout || ![layout.left, layout.top, layout.width, layout.height].every(Number.isFinite)
    || layout.width <= 0 || layout.height <= 0 || equivalentModelData(layout, panelSlicerGeometryBounds(geometry))) return geometry
  return slicerGeometryWithBounds(geometry, layout)
}

/** ONLYOFFICE sdkjs 9d213886, common/Drawings/Format/SlicerView.js setButtonWidth:
 * button width resizes the local drawing extent and updates its anchors. */
export function setPanelSlicerButtonWidth(draft: SlicerPanelEditDraft, value: number, total?: number): void {
  const viewport = panelSlicerMemberViewport(draft, total), layout = draft.layout
  if (!layout || !viewport || draft.lockedPosition || !Number.isFinite(value) || value <= 0) return
  const width = slicerWidthForMember(value, viewport), geometry = draft.drawingGeometry
  if (width > 100_000 || Math.abs(width - (geometry?.width ?? layout.width)) < 1e-9) return
  if (!geometry) { draft.layout = { ...layout, width }; return }
  // Carry any other pending bounds edits into the author's affine coordinates.
  draft.drawingGeometry = { ...geometryWithPendingBounds(geometry, layout), width }
  draft.layout = panelSlicerGeometryBounds(draft.drawingGeometry)
}

export function readPanelSlicerSettings(host: SlicerPanelHost, target: SlicerPanelTarget, slicerId: string): SlicerSettingsPanelSnapshot {
  const owner = captureSlicerPanelOwner(host, target), { workbook, view } = readSlicerPanelControl(owner, slicerId, 'slicer', false)
  const settings = readSlicerSettings(view), cacheId = readSlicerPanelRetainedCache(workbook, view)?.id
  owner.assertCurrent()
  return { owner, slicerId, cacheId, settings: cloneModel(settings) }
}

/** Comparing author presence keeps explicit defaults and own undefined distinct. Validation happens before dispatch. */
export function buildPanelSlicerSettingsPatch(current: SlicerPanelEditDraft, original: SlicerPanelEditDraft): Partial<SheetSlicerSettings> {
  const patch: Partial<SheetSlicerSettings> = {}
  for (const key of ['name', 'rowHeight', 'startItem', 'columnCount', 'showCaption', 'lockedPosition', 'style'] as const) {
    if (!equivalentModelData(current[key], original[key])) Object.assign(patch, { [key]: current[key] })
  }
  const caption = current.captionFromName ? undefined : current.caption
  const priorCaption = original.captionFromName ? undefined : original.caption
  if (!equivalentModelData(caption, priorCaption)) Object.assign(patch, { caption })
  return patch
}

export function buildPanelSlicerGeometryPatch(current: SlicerPanelEditDraft, original: SlicerPanelEditDraft): SlicerPanelGeometryPatch {
  const presentation = buildPanelSlicerPresentationPatch(current, original), patch: SlicerPanelGeometryPatch = {}
  for (const key of ['anchorType', 'keepRatio'] as const) if (Object.hasOwn(presentation, key)) Object.assign(patch, { [key]: presentation[key] })
  const geometry = current.drawingGeometry
  if (geometry && !equivalentModelData(geometry, original.drawingGeometry)) {
    patch.drawingGeometry = geometryWithPendingBounds(geometry, current.layout)
  } else if (presentation.layout) patch.layout = presentation.layout
  return patch
}

export function slicerSettingsPanelCurrent(snapshot: SlicerSettingsPanelSnapshot, published = false): boolean {
  if (!slicerPanelOwnerCurrent(snapshot.owner, published)) return false
  try {
    const workbook = snapshot.owner.getWorkbook(), view = workbook.slicers?.find(view => view.id === snapshot.slicerId && view.type === 'slicer' && view.hostSheetId === snapshot.owner.sheetId)
    return Boolean(view && readSlicerPanelRetainedCache(workbook, view)?.id === snapshot.cacheId)
  } catch { return false }
}

export function slicerSettingsPanelDraftError(snapshot: SlicerSettingsPanelSnapshot, current: SlicerPanelEditDraft, original: SlicerPanelEditDraft): string | undefined {
  try {
    normalizeSlicerSettingsPatch({ name: current.name, rowHeight: current.rowHeight, caption: current.captionFromName ? undefined : current.caption,
      startItem: current.startItem, columnCount: current.columnCount, showCaption: current.showCaption, lockedPosition: current.lockedPosition })
    const workbook = snapshot.owner.getWorkbook(), control = workbook?.slicers?.find(slicer => slicer.id === snapshot.slicerId)
    if (!workbook || !control) return '所选切片器已删除，请重新选择。'
    assertSlicerSettingsAvailable(workbook, control, normalizeSlicerSettingsPatch(buildPanelSlicerSettingsPatch(current, original)))
    return undefined
  } catch (failure) { return failure instanceof Error ? failure.message : String(failure) }
}

/** Pure settings use the public setter. A mixed geometry edit remains one existing content transaction. */
export async function applyPanelSlicerSettings(snapshot: SlicerSettingsPanelSnapshot, input: Partial<SheetSlicerSettings>,
  geometry: SlicerPanelGeometryPatch = {}, isCurrent: () => boolean = () => true): Promise<boolean> {
  const current = () => isCurrent() && slicerSettingsPanelCurrent(snapshot)
  if (!current()) throw new SlicerPanelError('STALE_SLICER_SETTINGS', '切片器设置已过期，请重新读取后再保存。')
  const { owner } = snapshot
  if (!canConfigurePanelSlicer(owner.host, owner.target, snapshot.slicerId)) return false
  const { workbook, view } = readSlicerPanelControl(owner, snapshot.slicerId, 'slicer', false)
  const patch = normalizeSlicerSettingsPatch(input)
  assertSlicerSettingsAvailable(workbook, view, patch)
  const context = { ...slicerPanelOwnerContext(owner), unitId: owner.unitId, hostSheetId: owner.sheetId, slicerId: snapshot.slicerId }
  if (Object.keys(geometry).length) return owner.execute({ id: 'sheet.command.update-slicer-presentation',
    input: { ...context, patch: { ...patch, ...cloneModel(geometry) } } }, isCurrent)
  return owner.execute({ id: 'sheet.command.update-slicer-settings', input: { ...context, patch } }, isCurrent)
}
