import type { OfficeStudio } from '../../api/office-studio.ts'

export interface SheetImageOpacityPreview {
  unitId: string
  subUnitId: string
  drawingId: string
  opacity: number
}
export const SHEET_IMAGE_PREVIEW_OPACITY = 'sheet.operation.preview-image-opacity'
type Preview = (input: SheetImageOpacityPreview) => boolean
const hosts = new WeakMap<OfficeStudio, Map<string, Preview>>()
export function bindSheetImageOpacityPreview(studio: OfficeStudio, unitId: string, preview: Preview) {
  const units = hosts.get(studio) ?? new Map<string, Preview>()
  const owner: Preview = input => preview(input)
  units.set(unitId, owner); hosts.set(studio, units)
  return { dispose() { if (units.get(unitId) === owner) units.delete(unitId) } }
}
export function requestSheetImageOpacityPreview(studio: OfficeStudio, input: SheetImageOpacityPreview): boolean {
  if (studio.isDisposed || !input || !Number.isFinite(input.opacity) || !input.drawingId || !input.subUnitId
    || !input.unitId || studio.activeWorkbookId !== input.unitId) return false
  const preview = hosts.get(studio)?.get(input.unitId)
  return preview?.({ ...input, opacity: Math.max(0, Math.min(1, input.opacity)) }) ?? false
}
