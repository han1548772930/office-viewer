import type { SheetSlicerCacheOptions } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'
import { normalizeSlicerCacheOptionsPatch } from './slicer-cache-options.ts'
import { canConfigurePanelSlicer, SlicerPanelError, type SlicerPanelTarget } from './slicer-panel-state.ts'
import { captureSlicerPanelOwner, readSlicerPanelControl, readSlicerPanelRetainedCache, slicerPanelOwnerContext, slicerPanelOwnerCurrent, type SlicerPanelOwner, type SlicerPanelHost } from './slicer-panel-owner.ts'

export interface SlicerCacheOptionsPanelSnapshot { owner: SlicerPanelOwner; slicerId: string; cacheId?: string; options: SheetSlicerCacheOptions }
export const SLICER_CACHE_OPTIONS_DEFAULT = '__document_default__'

export function readPanelSlicerCacheOptions(host: SlicerPanelHost, target: SlicerPanelTarget, slicerId: string): SlicerCacheOptionsPanelSnapshot {
  const owner = captureSlicerPanelOwner(host, target), { workbook, view } = readSlicerPanelControl(owner, slicerId, 'slicer', false)
  const cache = readSlicerPanelRetainedCache(workbook, view), cacheId = cache?.id, options = normalizeSlicerCacheOptionsPatch(cache?.options ?? {})
  owner.assertCurrent()
  return { owner, slicerId, cacheId, options: cloneModel(options) }
}

export function buildPanelSlicerCacheOptionsPatch(current: SheetSlicerCacheOptions, original: SheetSlicerCacheOptions): Partial<SheetSlicerCacheOptions> {
  const patch: Partial<SheetSlicerCacheOptions> = {}
  for (const key of ['sortOrder', 'customListSort', 'crossFilter', 'hideItemsWithNoData'] as const) {
    if (!equivalentModelData(current[key], original[key])) Object.assign(patch, { [key]: current[key] })
  }
  return patch
}

/** Select defaults are UI sentinels; only a real optional-property clear enters the command DTO. */
export function setPanelSlicerCacheOption(options: SheetSlicerCacheOptions, key: keyof SheetSlicerCacheOptions, value: unknown): SheetSlicerCacheOptions {
  const normalized = value === SLICER_CACHE_OPTIONS_DEFAULT ? undefined
    : (key === 'customListSort' || key === 'hideItemsWithNoData') && (value === 'true' || value === 'false') ? value === 'true' : value
  const patch = normalizeSlicerCacheOptionsPatch({ [key]: normalized }), next = cloneModel(options)
  if (patch[key] === undefined) delete next[key]
  else Object.assign(next, patch)
  return next
}

export function slicerCacheOptionsPanelCurrent(snapshot: SlicerCacheOptionsPanelSnapshot, published = false): boolean {
  if (!slicerPanelOwnerCurrent(snapshot.owner, published)) return false
  try {
    const workbook = snapshot.owner.getWorkbook(), view = workbook.slicers?.find(view => view.id === snapshot.slicerId && view.type === 'slicer' && view.hostSheetId === snapshot.owner.sheetId)
    return Boolean(view && readSlicerPanelRetainedCache(workbook, view)?.id === snapshot.cacheId)
  } catch { return false }
}

export async function applyPanelSlicerCacheOptions(snapshot: SlicerCacheOptionsPanelSnapshot, input: Partial<SheetSlicerCacheOptions>,
  isCurrent: () => boolean = () => true, prepared?: (patch: Partial<SheetSlicerCacheOptions>) => void): Promise<boolean> {
  const current = () => isCurrent() && slicerCacheOptionsPanelCurrent(snapshot)
  if (!current()) throw new SlicerPanelError('STALE_SLICER_CACHE_OPTIONS', '排序设置已过期，请重新读取后再保存。')
  const { owner } = snapshot
  if (!canConfigurePanelSlicer(owner.host, owner.target, snapshot.slicerId)) return false
  const patch = normalizeSlicerCacheOptionsPatch(input)
  prepared?.(patch)
  return owner.execute({ id: 'sheet.command.patch-slicer-cache-options', input: { ...slicerPanelOwnerContext(owner),
    unitId: owner.unitId, hostSheetId: owner.sheetId, slicerId: snapshot.slicerId, patch } }, isCurrent)
}
