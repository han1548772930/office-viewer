import type { DrawingAffineMatrix } from '../domain/drawing-affine.ts'
import type { SheetCellPattern } from '../domain/sheet-cell-pattern-fill.ts'
import type { SheetDrawingLeafRef } from '../domain/sheet-drawings.ts'

/** All scene coordinates are CSS pixels. The surface applies device pixel ratio. */
export interface RenderRect { x: number; y: number; width: number; height: number }
/** A drawing owner supplies its content; the worksheet owns the common stacking order. */
export interface DrawingCommandOwner {
  /** Logical run represented by this draw. Shaped runs attach once to the first painted glyph. */
  printedRun?: RenderRect & { text: string; href?: string | null }
  drawingRef?: SheetDrawingLeafRef
  drawingOverlay?: boolean
  /** Maps local command CSS pixels into the scene; clip is always in scene coordinates. */
  matrix?: DrawingAffineMatrix
  /** Applied in local coordinates before matrix. Useful for a rotated or sheared control's content. */
  localClip?: RenderRect
  /** Opt-in for untransformed axis-aligned strokes: uniform backing-pixel thickness and pane clipping. */
  pixelSnap?: boolean
  /** Fixed sheet grid/header/author borders use backing pixels. Selection UI
   * continues to use CSS-pixel widths and must leave this flag unset. */
  physicalPixelWidth?: boolean
}
export interface DashedStroke {
  /** CSS-pixel dash/gap lengths along the original unclipped path. */
  dash?: readonly number[]
  /** Phase advances along the path; animation owners supply time, drivers do not run timers. */
  dashOffset?: number
  lineCap?: 'butt' | 'round' | 'square'
}
export interface RectCommand extends RenderRect, DrawingCommandOwner, DashedStroke { kind: 'rect'; fill: string; stroke?: string; strokeWidth?: number; clip?: RenderRect; pattern?: { name: SheetCellPattern; color: string; unit: number } }
export interface LineCommand extends DrawingCommandOwner, DashedStroke { kind: 'line'; x1: number; y1: number; x2: number; y2: number; color: string; width?: number; clip?: RenderRect }
export interface PolygonCommand extends DrawingCommandOwner { kind: 'polygon'; points: Array<{ x: number; y: number }>; fill: string; clip?: RenderRect }
export interface TextCommand extends DrawingCommandOwner { kind: 'text'; x: number; y: number; text: string; font: string; color: string; direction?: 'ltr' | 'rtl'; align?: 'left' | 'center' | 'right'; baseline?: 'top' | 'middle' | 'alphabetic' | 'bottom'; maxWidth?: number; rotation?: number; clip?: RenderRect }
export interface ImageCommand extends RenderRect, DrawingCommandOwner {
  /** Glyph tiles are ink, not opaque image overlays. */
  printedGlyph?: boolean
  kind: 'image'; source: CanvasImageSource; sourceVersion?: number; opacity?: number; clip?: RenderRect
  /** Fractions of the complete source bitmap; out-of-bounds portions leave empty destination space. */
  sourceRect?: RenderRect
  /** Degrees around the center of the destination frame. */
  rotation?: number
  flipX?: boolean
  flipY?: boolean
  /** The inherited matrix is applied after the image's local rotation and flips. */
}
export type DrawCommand = RectCommand | LineCommand | PolygonCommand | TextCommand | ImageCommand
/** Immutable prefix of scene.commands. Replace this owner when its commands,
 * image versions, permissions or layout change; drivers retain one backing layer. */
export interface RetainedSceneBackground { readonly commands: readonly DrawCommand[] }
export interface RenderScene {
  width: number; height: number; background?: string; commands: DrawCommand[]
  retainedBackground?: RetainedSceneBackground
}
export type ReadonlyRenderScene = Omit<RenderScene, 'commands'> & { readonly commands: readonly DrawCommand[] }
export type RenderBackend = 'webgpu' | 'canvas2d'
export interface RenderSurfaceOptions { preferredBackend?: RenderBackend; onBackendChange?: (backend: RenderBackend, reason?: string) => void }
export interface RenderSurface {
  readonly backend: RenderBackend
  readonly canvas: HTMLCanvasElement
  resize(cssWidth: number, cssHeight: number, dpr?: number): void
  render(scene: RenderScene): void
  dispose(): void
}
export interface RenderDriver {
  readonly backend: RenderBackend
  resize(width: number, height: number, dpr: number): void
  render(scene: ReadonlyRenderScene): void
  dispose(): void
}
