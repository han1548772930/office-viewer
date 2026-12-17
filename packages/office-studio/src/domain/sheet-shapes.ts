import type { DocumentModel, CellScalar } from './model.ts'
import type { SheetImageResource } from './sheet-images.ts'
import type { DrawingAffineGeometry, DrawingAffineMatrix } from './drawing-affine.ts'
import type { DrawingMLEffect, DrawingMLEffectGraph } from './drawingml-effects.ts'

/** Shape paint/behavior author data. The single SheetDrawingShapeDTO owns its
 * id, source geometry, affine frame, placement and this appearance payload. */
export type SheetShapeGuideValue = number | string
/** Host-neutral input to the one geometry/text/paint engine. Worksheet and
 * document placement/permission/history are supplied by their own adapters. */
export interface ShapeRenderInput {
  id: string; name?: string; description?: string; visible?: boolean; selectable?: boolean
  source: { kind: 'preset'; preset: string; adjustments?: Record<string, number> } | { kind: 'path'; path: string; viewBox: { left: number; top: number; width: number; height: number } } | { kind: 'custom'; geometry: SheetShapePresetGeometry; adjustments?: Record<string, number> }
  geometry: DrawingAffineGeometry; shapeData?: SheetShapeData; metadata?: Record<string, unknown>
}
export interface SheetShapeGuide { name: string; formula: string }
export interface SheetShapeGeometryPath {
  width?: number; height?: number; fill?: 'none' | 'norm' | 'lighten' | 'lightenLess' | 'darken' | 'darkenLess' | 'evenodd'; stroke?: boolean; extrusion?: boolean
  commands: Array<{ kind: 'move' | 'line' | 'cubic' | 'quadratic' | 'arc' | 'close'; values: SheetShapeGuideValue[] }>
}
export interface SheetShapeAdjustHandle {
  kind: 'xy' | 'polar'; x: SheetShapeGuideValue; y: SheetShapeGuideValue; xGuide?: string; yGuide?: string; radiusGuide?: string; angleGuide?: string
  minX?: SheetShapeGuideValue; maxX?: SheetShapeGuideValue; minY?: SheetShapeGuideValue; maxY?: SheetShapeGuideValue
  minRadius?: SheetShapeGuideValue; maxRadius?: SheetShapeGuideValue; minAngle?: SheetShapeGuideValue; maxAngle?: SheetShapeGuideValue
}
/** Namespace-free DrawingML geometry definitions. No executable JS functions. */
export interface SheetShapePresetGeometry {
  adjustments: SheetShapeGuide[]; guides: SheetShapeGuide[]; handles: SheetShapeAdjustHandle[]
  connections: Array<{ x: SheetShapeGuideValue; y: SheetShapeGuideValue; angle: SheetShapeGuideValue }>
  textRect: { left: SheetShapeGuideValue; top: SheetShapeGuideValue; right: SheetShapeGuideValue; bottom: SheetShapeGuideValue }
  paths: SheetShapeGeometryPath[]
}
export interface SheetShapeMarker { row: number; column: number; rowOffset: number; columnOffset: number }
export const SheetShapePlacementKinds = { None: 'none', Position: 'position', Both: 'both' } as const
export type SheetShapePlacement =
  | { kind: typeof SheetShapePlacementKinds.None; left: number; top: number; width: number; height: number }
  | { kind: typeof SheetShapePlacementKinds.Position; from: SheetShapeMarker; width: number; height: number }
  | { kind: typeof SheetShapePlacementKinds.Both; from: SheetShapeMarker; to: SheetShapeMarker }
export interface SheetShapeGradientStop { position: number; color: string; opacity?: number }
export interface SheetShapeFill {
  kind: 'none' | 'solid' | 'gradient' | 'pattern' | 'picture'; color?: string; opacity?: number
  gradient?: { kind: 'linear' | 'radial' | 'angular' | 'diamond'; angle?: number; scaled?: boolean; rotateWithShape?: boolean; flip?: 'none' | 'x' | 'y' | 'xy'; tileRect?: { left: number; top: number; right: number; bottom: number }; stops: SheetShapeGradientStop[]; path?: 'circle' | 'rect' | 'shape'; focus?: { left?: number; top?: number; right?: number; bottom?: number } }
  pattern?: { preset: string; foreground: string; background: string }
  picture?: { resource: SheetImageResource; mode: 'stretch' | 'tile'; crop?: { left: number; top: number; right: number; bottom: number }; stretch?: { left: number; top: number; right: number; bottom: number }; tile?: { scaleX?: number; scaleY?: number; offsetX?: number; offsetY?: number; alignment?: 'tl' | 't' | 'tr' | 'l' | 'ctr' | 'r' | 'bl' | 'b' | 'br'; flip?: 'none' | 'x' | 'y' | 'xy'; dpi?: number }; rotateWithShape?: boolean; effects?: DrawingMLEffectGraph }
}
export interface SheetShapeArrow { kind: 'none' | 'triangle' | 'open' | 'diamond' | 'stealth' | 'oval'; width?: 'small' | 'medium' | 'large'; length?: 'small' | 'medium' | 'large' }
export interface SheetShapeStroke {
  fill: SheetShapeFill; width: number; dash?: 'solid' | 'roundDot' | 'squareDot' | 'dash' | 'dashDot' | 'longDash' | 'longDashDot' | 'longDashDotDot' | 'systemDash' | 'systemDashDot' | 'systemDashDotDot'
  join?: 'miter' | 'round' | 'bevel'; cap?: 'flat' | 'round' | 'square'; startArrow?: SheetShapeArrow; endArrow?: SheetShapeArrow
}
export type SheetShapeEffectAlignment = 'tl' | 't' | 'tr' | 'l' | 'ctr' | 'r' | 'bl' | 'b' | 'br'
export interface SheetShapeShadow { kind?: 'outer' | 'inner' | 'preset'; preset?: string; color: string; opacity: number; blur: number; distance: number; angle: number; scaleX?: number; scaleY?: number; skewX?: number; skewY?: number; rotateWithShape?: boolean; alignment?: SheetShapeEffectAlignment }
export interface SheetShapeEffects {
  graph?: DrawingMLEffectGraph
  /** Additional native effectLst operations. Legacy fields remain the same
   * editable owners for shadow/glow/reflection/soft edge. */
  list?: DrawingMLEffect[]
  shadow?: SheetShapeShadow; glow?: { color: string; opacity: number; radius: number }; softEdge?: number
  reflection?: { blur?: number; startAlpha?: number; endAlpha?: number; startPosition?: number; endPosition?: number; distance?: number; direction?: number; fadeDirection?: number; scaleX?: number; scaleY?: number; skewX?: number; skewY?: number; rotateWithShape?: boolean; alignment?: SheetShapeEffectAlignment }
  scene3d?: { camera: { preset: string; fieldOfView?: number; zoom?: number; rotation?: { latitude?: number; longitude?: number; revolution?: number } }; light: { preset: string; direction: string; rotation?: { latitude?: number; longitude?: number; revolution?: number } }; backdrop?: { anchor: { x: number; y: number; z: number }; normal: { x: number; y: number; z: number }; up: { x: number; y: number; z: number } } }
  shape3d?: { z?: number; depth?: number; contourWidth?: number; material?: string; extrusionColor?: string; contourColor?: string; topBevel?: { preset?: string; width?: number; height?: number }; bottomBevel?: { preset?: string; width?: number; height?: number } }
}
export interface SheetShapeTextRun { text: string; fontFamily?: string; fontSize?: number; bold?: boolean; italic?: boolean; underline?: boolean; strike?: boolean; color?: string; hyperlink?: string; fill?: SheetShapeFill; stroke?: SheetShapeStroke }
export interface SheetShapeTextWarp { preset: string; adjustments?: Record<string, number> }
export interface SheetShapeText {
  text: string; runs?: SheetShapeTextRun[]; document?: DocumentModel
  /** Independent text frame; its matrix maps local text pixels into the owning
   * shape's local coordinate system. Canvas and Office conversion share it. */
  geometry?: DrawingAffineGeometry
  fontFamily?: string; fontSize?: number; bold?: boolean; italic?: boolean; underline?: boolean; strike?: boolean; color?: string; fill?: SheetShapeFill
  stroke?: SheetShapeStroke
  align?: 'left' | 'center' | 'right' | 'justify' | 'distributed'; verticalAlign?: 'top' | 'middle' | 'bottom'; direction?: 'horizontal' | 'vertical' | 'vertical270' | 'stacked' | 'eastAsianVertical' | 'mongolianVertical' | 'wordArtVerticalRtl'
  wrap?: boolean; autoFit?: 'none' | 'shrink' | 'resize'; overflow?: 'overflow' | 'clip' | 'ellipsis'; fontScale?: number; lineSpaceReduction?: number
  padding?: { left: number; top: number; right: number; bottom: number }; effects?: SheetShapeEffects
  warp?: SheetShapeTextWarp
}
/** x/y and connector.route are local CSS pixels before geometry.matrix.
 * A binding resolves its target's connection site without replacing the saved
 * fallback coordinates; free endpoints follow the connector's own transform. */
export interface SheetShapeEndpoint { shapeId?: string; connectionIndex?: number; x: number; y: number }
export interface SheetShapeConnector { start: SheetShapeEndpoint; end: SheetShapeEndpoint; route?: Array<{ x: number; y: number }>; routing?: 'straight' | 'orthogonal' | 'curved'; startArrow?: SheetShapeArrow; endArrow?: SheetShapeArrow }
export interface SheetShapeFormulaBinding { formula: string; animationEnabled?: boolean; numberFormat?: string; lastValue?: CellScalar; lastError?: string }
export interface SheetSmartArtInstruction {
  operation: string; scope: string
  /** If present, the ordered list is authoritative; attributes is exactly its
   * last-value-by-name projection, retained for older native adapters. */
  parameters?: Array<{ name: string; scope?: string; value: string }>
  attributes: Record<string, string>; text?: string; children: SheetSmartArtInstruction[]
}
export interface SheetSmartArtNode { id: string; parentId?: string; childIds: string[]; role: 'node' | 'assistant' | 'transition' | 'document'; text: SheetShapeText; fontSizeMode?: 'automatic' | 'manual'; formatOverrides?: { color?: boolean; family?: boolean; alignment?: boolean; wrap?: boolean } }
/** matrix, when present, maps the local width/height basis into the SmartArt
 * viewport. It is authoritative; rotation/flips are then projection hints. */
export interface SheetSmartArtTransform { left: number; top: number; width: number; height: number; rotation?: number; flipX?: boolean; flipY?: boolean; matrix?: DrawingAffineMatrix }
export interface SheetSmartArtPresentationShape {
  id: string; name?: string; role: 'node' | 'connector' | 'background' | 'decoration' | 'image' | 'text'; dataNodeIds: string[]
  source: { preset: string; adjustments?: Record<string, number>; geometry?: SheetShapePresetGeometry }; geometry: SheetSmartArtTransform
  textGeometry?: Omit<SheetSmartArtTransform, 'flipX' | 'flipY'>; data: SheetShapeData
  sourceId?: string; targetId?: string; textBindings?: Array<{ nodeId: string; paragraphIndex: number }>
  presentationPointId?: string; textSource?: 'dataNode' | 'presentation'; textBodyPadding?: NonNullable<SheetShapeText['padding']>; styleReference?: SheetSmartArtInstruction
}
export interface SheetSmartArtData {
  version: 1; viewport: { width: number; height: number }; layout: { id: string; category: string; maxDepth?: number; supportsAssistant?: boolean; supportsAddAfter?: boolean }; direction: 'ltr' | 'rtl'
  rootNodeIds: string[]; nodes: Record<string, SheetSmartArtNode>; presentationOrder: string[]; presentationShapes: Record<string, SheetSmartArtPresentationShape>
  quickStyleId?: string; colorStyleId?: string; structureDirty?: boolean
  topology?: { pointOrder: string[]; points: Record<string, { id: string; kind: string; properties: Record<string, string>; text?: SheetShapeText; program?: SheetSmartArtInstruction; connectionId?: string; layoutVariableOrder?: string[]; layoutVariables?: Record<string, Record<string, string>>; formatOverrides?: SheetSmartArtNode['formatOverrides']; data?: SheetShapeData }>; connectionOrder: string[]; connections: Record<string, { id: string; kind?: string; sourceId: string; targetId: string; sourceOrder: number; targetOrder: number; properties?: Record<string, string>; presentationId?: string }> }
  definitions?: { layout?: SheetSmartArtInstruction; quickStyle?: SheetSmartArtInstruction; colorStyle?: SheetSmartArtInstruction }
}
export interface SheetShapeData {
  version: 1; fill?: SheetShapeFill; stroke?: SheetShapeStroke; text?: SheetShapeText; effects?: SheetShapeEffects; connector?: SheetShapeConnector
  pathStrokes?: SheetShapeStroke[]
  formulaBinding?: SheetShapeFormulaBinding; smartArt?: SheetSmartArtData; sketch?: 'none' | 'curved' | 'freehand' | 'handDrawn'; quickStyleId?: string; isTextBox?: boolean
}

export function sheetShapePathStroke(data: SheetShapeData | undefined, pathIndex: number): SheetShapeStroke | undefined {
  return data?.stroke ?? data?.pathStrokes?.[pathIndex]
}
