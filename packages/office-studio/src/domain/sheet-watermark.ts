import type { SheetImageResource } from './sheet-images.ts'

export const SHEET_WATERMARK_TYPES = { UserInfo: 'userInfo', Text: 'text', Image: 'image' } as const
export type SheetWatermarkType = typeof SHEET_WATERMARK_TYPES[keyof typeof SHEET_WATERMARK_TYPES]
export interface SheetWatermarkGeneralConfig {
  x: number; y: number; repeat: boolean; spacingX: number; spacingY: number; rotate: number; opacity: number
}
export interface SheetWatermarkTextConfig extends SheetWatermarkGeneralConfig {
  content?: string; fontSize: number; color: string; bold: boolean; italic: boolean; direction: 'ltr' | 'rtl' | 'inherit'
}
export interface SheetWatermarkImageConfig extends SheetWatermarkGeneralConfig {
  url: string; width: number; height: number; maintainAspectRatio: boolean; originRatio: number
  /** Embedded media retains its actual bytes; URL-only public input is prepared
   * asynchronously for display/export and never pretends to own decoded data. */
  resource?: SheetImageResource
}
export interface SheetWatermarkUserInfoConfig extends Omit<SheetWatermarkTextConfig, 'content'> {
  name: boolean; email: boolean; phone: boolean; uid: boolean
}
export interface SheetWatermarkModel {
  version: 1
  type: SheetWatermarkType
  config: { text?: SheetWatermarkTextConfig; image?: SheetWatermarkImageConfig; userInfo?: SheetWatermarkUserInfoConfig }
}
export interface SheetWatermarkUser { name?: string; email?: string; phone?: string; uid?: string }
