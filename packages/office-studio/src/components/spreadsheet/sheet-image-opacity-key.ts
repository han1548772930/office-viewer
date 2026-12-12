import type { InjectionKey } from 'vue'
import type { SheetImageEditorRequest } from './use-sheet-images.ts'

export const SheetImageOpacityKey: InjectionKey<{
  preview(request: SheetImageEditorRequest, opacity: number): void
  current(sheetId: string, userId: string): { drawingId: string; opacity: number } | undefined
}> = Symbol('sheet-image-opacity')
