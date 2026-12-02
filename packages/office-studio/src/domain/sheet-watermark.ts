import type { SheetImageResource } from './sheet-images.ts'
import type { ShapeRenderInput, SheetShapeEffects, SheetShapeFill, SheetShapeStroke, SheetShapeTextWarp, SheetShapeText } from './sheet-shapes.ts'

export const SHEET_WATERMARK_TYPES = { UserInfo: 'userInfo', Text: 'text', Image: 'image' } as const
export type SheetWatermarkType = typeof SHEET_WATERMARK_TYPES[keyof typeof SHEET_WATERMARK_TYPES]
export interface SheetWatermarkGeneralConfig {
  x: number; y: number; repeat: boolean; spacingX: number; spacingY: number; rotate: number; opacity: number
  /** Mirror inside the content bounds before applying its authored rotation. */
  flipX?: boolean; flipY?: boolean
  shape?: SheetWatermarkShapePaint
}
export interface SheetWatermarkTextPaint { fill?: SheetShapeFill; stroke?: SheetShapeStroke; effects?: SheetShapeEffects }
export interface SheetWatermarkShapePaint extends SheetWatermarkTextPaint { source?: ShapeRenderInput['source'] }
export interface SheetWatermarkTextConfig extends SheetWatermarkGeneralConfig {
  content?: string; fontSize: number; color: string; bold: boolean; italic: boolean; direction: 'ltr' | 'rtl' | 'inherit'
  fontFamily?: string
  /** Optional native text-path bounds in Canvas CSS pixels; supplied together. */
  fitWidth?: number; fitHeight?: number
  /** Author runs use the shared document text/paragraph layout engine. */
  richText?: SheetWatermarkRichText
}
export interface SheetWatermarkTextRun {
  text: string; fontFamily: string; fontSize: number; color: string; opacity: number
  bold: boolean; italic: boolean; underline: boolean; strike: boolean
  verticalAlign: 'baseline' | 'subscript' | 'superscript'
  /** Word w:rtl overrides weak/neutral character classes within this run. */
  rightToLeft?: boolean
  paint?: SheetWatermarkTextPaint
  /** Script-specific font runs from one native run share their alpha owner. */
  paintGroup?: string
}
export interface SheetWatermarkTextTabStop {
  position: number; align: 'left' | 'center' | 'right' | 'decimal' | 'bar'
  leader: 'none' | 'dots' | 'dashes' | 'underline' | 'middleDots'
}
export interface SheetWatermarkTextParagraph {
  runs: SheetWatermarkTextRun[]; align: 'left' | 'center' | 'right' | 'justify'; direction: 'ltr' | 'rtl' | 'auto'
  lineHeight: number; spacingRule: 'auto' | 'exact' | 'atLeast'; spaceBefore: number; spaceAfter: number
  indentStart: number; indentEnd: number; indentFirstLine: number
  /** CSS pixels measured from the paragraph's logical start edge. */
  tabStops?: SheetWatermarkTextTabStop[]; defaultTabSize?: number
}
export interface SheetWatermarkRichText {
  paragraphs: SheetWatermarkTextParagraph[]; width: number; height: number
  marginLeft: number; marginTop: number; marginRight: number; marginBottom: number
  anchor: 'top' | 'center' | 'bottom' | 'justify' | 'distributed'; wrap: boolean
  /** Native normal-autofit cache, retained as the initial layout constraint. */
  fontScale?: number; lineSpacingReduction?: number
  overflowX?: 'clip' | 'overflow'; overflowY?: 'clip' | 'overflow'
  direction?: SheetShapeText['direction']; rotation?: number; upright?: boolean
  columnCount?: number; columnSpacing?: number; rightToLeftColumns?: boolean
  firstLastParagraphSpacing?: boolean; anchorCenter?: boolean
  warp?: SheetShapeTextWarp
  /** box stretches the complete WordArt layout; shrink only scales down a
   * textbox; none keeps natural font sizes and clips to the authored box. */
  fit: 'box' | 'shrink' | 'none' | 'resize'
}
/** Fractions of the original image or destination box. Negative sides retain
 * transparent padding; the remaining rectangle must have positive extents. */
export interface SheetWatermarkImageRect { left: number; top: number; right: number; bottom: number }
export interface SheetWatermarkImageTile {
  offsetX: number; offsetY: number; scaleX: number; scaleY: number
  align: 'tl' | 't' | 'tr' | 'l' | 'ctr' | 'r' | 'bl' | 'b' | 'br'
  flip: 'none' | 'x' | 'y' | 'xy'
  /** Native image density; omitted values use 96 CSS pixels per inch. */
  dpi?: number
}
export interface SheetWatermarkImageConfig extends SheetWatermarkGeneralConfig {
  url: string; width: number; height: number; maintainAspectRatio: boolean; originRatio: number
  /** Embedded media retains its actual bytes; URL-only public input is prepared
   * asynchronously for display/export and never pretends to own decoded data. */
  resource?: SheetImageResource
  crop?: SheetWatermarkImageRect
  fillRect?: SheetWatermarkImageRect
  /** Repeat the source image inside this watermark's own box. The outer page
   * repetition remains the independent general.repeat setting. */
  tile?: SheetWatermarkImageTile
}
export interface SheetWatermarkUserInfoConfig extends Omit<SheetWatermarkTextConfig, 'content' | 'richText'> {
  name: boolean; email: boolean; phone: boolean; uid: boolean
}
export interface SheetWatermarkModel {
  version: 1
  type: SheetWatermarkType
  config: { text?: SheetWatermarkTextConfig; image?: SheetWatermarkImageConfig; userInfo?: SheetWatermarkUserInfoConfig }
}
export interface SheetWatermarkUser { name?: string; email?: string; phone?: string; uid?: string }
