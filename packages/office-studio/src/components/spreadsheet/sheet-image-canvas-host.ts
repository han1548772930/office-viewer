import type { InjectionKey } from 'vue'

export type SheetImagePopupTransform = 'flipH' | 'flipV' | 'reset'
export interface SheetImageCropOwner { imageId: string; sheetId: string; owner: object }
export interface SheetImageCanvasTarget {
  unitId?: string
  sheetId: string
  imageId: string
  expectedRevision?: number
  expectedHistoryGeneration?: number
}
export interface SheetImageCanvasHost {
  bindCrop(read: () => SheetImageCropOwner | undefined): () => void
  transform(target: SheetImageCanvasTarget, action: SheetImagePopupTransform): boolean
}
export const SheetImageCanvasHostKey: InjectionKey<SheetImageCanvasHost> = Symbol('sheet-image-canvas-host')

/** A replaced canvas must not clear the new owner's reader when its watcher retires. */
export function createSheetImageCropReader() {
  let current: (() => SheetImageCropOwner | undefined) | undefined
  return {
    bind(read: () => SheetImageCropOwner | undefined) {
      current = read
      return () => { if (current === read) current = undefined }
    },
    read: () => current?.(),
  }
}
