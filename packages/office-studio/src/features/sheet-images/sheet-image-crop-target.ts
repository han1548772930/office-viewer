import type { SheetImageCommandInput } from './sheet-image-commands.ts'

export interface SheetImageCropTarget {
  unitId?: string
  sheetId: string
  imageId: string
  revision?: number
  generation?: number
}

/** A close operation must address the original session even if several aliases are supplied. */
export function sheetImageCropTargetMatches(target: SheetImageCropTarget, input: SheetImageCommandInput): boolean {
  const { unitId, sheetId, imageId } = target
  return !input.signal?.aborted && Boolean(imageId)
    && (input.unitId === undefined || input.unitId === unitId)
    && (!input.host || input.host.unitId === unitId && input.host.sheetId === sheetId)
    && [input.sheetId, input.subUnitId].every(id => id === undefined || id === sheetId)
    && [input.imageId, input.drawingId].every(id => id === undefined || id === imageId)
    && [input.imageIds, input.drawingIds].every(ids => !ids || ids.length === 1 && ids[0] === imageId)
    && (!input.drawings || input.drawings.length === 1 && input.drawings.every(item => item.drawingId === imageId
      && (item.unitId === undefined || item.unitId === unitId) && (item.subUnitId === undefined || item.subUnitId === sheetId)))
    && (!input.selection || input.selection.length === 1 && input.selection[0]?.kind === 'image' && input.selection[0].id === imageId)
    && (input.expectedRevision === undefined || input.expectedRevision === target.revision)
    && (input.expectedHistoryGeneration === undefined || input.expectedHistoryGeneration === target.generation)
}
