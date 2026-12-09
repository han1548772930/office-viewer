/**
 * Copyright 2023-present DreamNum Co., Ltd.
 * Licensed under the Apache License, Version 2.0.
 * Source and full license: third_party/univer-transformer/NOTICE and LICENSE.
 * Adapted from fixed Univer 6a0969cc scene.transformer.ts / transformer-config.ts.
 */
import { drawingAffineBounds, drawingAffinePoint, type DrawingAffineGeometry } from '../../domain/drawing-affine.ts'
import type { DrawCommand, RenderRect } from '../../rendering/contracts.ts'
import { editorOutlineCommands } from '../../rendering/editor-outline.ts'
import { placeRotationHandle, type IRotationHandleObstacle, type IRotationHandlePlacement } from '../../rendering/drawing-transformer-rotation.ts'
import type { GridViewport, SpreadsheetGeometry } from '../../rendering/spreadsheet/layout.ts'
import { sheetDrawingPaneLayouts, type SheetDrawingHandle, type SheetDrawingPaneLayout } from './sheet-drawing-viewport.ts'

type Point = { x: number; y: number }
// Keep the public clockwise helper unchanged; controls use the fixed draw order.
export const SHEET_DRAWING_CONTROL_ORDER = ['nw', 'n', 'ne', 'w', 'e', 'sw', 's', 'se'] as const
export interface SheetDrawingResizeControl {
  handle: Exclude<SheetDrawingHandle, 'rotate'>; center: Point; width: number; height: number; radius: number; angle: number; cursor: string
}
export interface SheetDrawingControls {
  outline: readonly Point[]
  resize: readonly SheetDrawingResizeControl[]
  angle: number
  clip: RenderRect
  rotation?: IRotationHandlePlacement & { controlCenter: Point; iconCenter: Point }
}
export interface SheetDrawingControlPane extends SheetDrawingPaneLayout { controls: SheetDrawingControls }
interface ControlOptions {
  previousSide?: IRotationHandlePlacement['side']
  allowedHandle?(handle: SheetDrawingHandle): boolean
  obstacles?: readonly IRotationHandleObstacle[]
}
export function sheetDrawingPointInPane(point: Point, clip: RenderRect): boolean {
  return point.x >= clip.x && point.y >= clip.y && point.x < clip.x + clip.width && point.y < clip.y + clip.height
}

/** A screen-space transformer retains constant artwork sizes through zoom,
 * shear and reflection. Edge gaps are measured along the two edge normals;
 * capsules and the rotation icon use orthogonal screen axes. */
export function sheetDrawingControlLayout(frame: DrawingAffineGeometry, clip: RenderRect, options: ControlOptions = {}): SheetDrawingControls | undefined {
  const origin = drawingAffinePoint(frame.matrix, 0, 0), right = drawingAffinePoint(frame.matrix, frame.width, 0),
    bottom = drawingAffinePoint(frame.matrix, 0, frame.height),
    u = { x: right.x - origin.x, y: right.y - origin.y }, v = { x: bottom.x - origin.x, y: bottom.y - origin.y },
    area = Math.abs(u.x * v.y - u.y * v.x), ul = Math.hypot(u.x, u.y), vl = Math.hypot(v.x, v.y)
  if (![area, ul, vl, clip.x, clip.y, clip.width, clip.height].every(Number.isFinite)
    || !ul || !vl || area / Math.max(ul, vl) < 1e-6 || clip.width <= 0 || clip.height <= 0) return
  const project = (x: number, y: number, dx = 0, dy = 0): Point => ({
    x: origin.x + u.x * (x + dx * vl / area) + v.x * (y + dy * ul / area),
    y: origin.y + u.y * (x + dx * vl / area) + v.y * (y + dy * ul / area),
  }), angle = Math.atan2(u.y, u.x),
    outline = [project(0, 0, -3.5, -3.5), project(1, 0, 2.5, -3.5), project(1, 1, 2.5, 2.5), project(0, 1, -3.5, 2.5)],
    resize = SHEET_DRAWING_CONTROL_ORDER.filter(handle => options.allowedHandle?.(handle) !== false).map(handle => {
      const horizontal = handle === 'n' || handle === 's', vertical = handle === 'e' || handle === 'w',
        x = handle.includes('w') ? 0 : handle.includes('e') ? 1 : .5, y = handle.includes('n') ? 0 : handle.includes('s') ? 1 : .5,
        dx = (x - .5) * 2 * u.x / ul + (y - .5) * 2 * v.x / vl,
        dy = (x - .5) * 2 * u.y / ul + (y - .5) * 2 * v.y / vl,
        sector = (Math.round(Math.atan2(dy, dx) / (Math.PI / 4)) + 8) % 8
      return { handle, center: project(x, y, (handle.includes('w') ? -3 : handle.includes('e') ? 3 : 0) - .75,
        (handle.includes('n') ? -3 : handle.includes('s') ? 3 : 0) - .75),
      width: horizontal ? 16 : vertical ? 5 : 8, height: horizontal ? 5 : vertical ? 16 : 8, radius: horizontal || vertical ? 2.5 : 4,
      angle: vertical ? Math.atan2(v.y, v.x) - Math.PI / 2 : angle,
      cursor: `${['e', 'se', 's', 'sw', 'w', 'nw', 'n', 'ne'][sector]}-resize` }
    }),
    candidate = (side: 'top' | 'bottom') => ({ side, center: project(.5, side === 'top' ? 0 : 1, 0, side === 'top' ? -41 : 41),
      attachment: project(.5, side === 'top' ? 0 : 1, 0, side === 'top' ? -3 : 3) }),
    preferred = candidate('bottom'), opposite = candidate('top'), bounds = drawingAffineBounds(frame),
    nearPane = (point: Point, radius: number) => point.x + radius >= clip.x && point.y + radius >= clip.y
      && point.x - radius < clip.x + clip.width && point.y - radius < clip.y + clip.height
  // A distant frozen-pane copy must not gain an unrelated inset rotate button.
  if (bounds.left + bounds.width + 9 < clip.x || bounds.top + bounds.height + 9 < clip.y
    || bounds.left - 9 >= clip.x + clip.width || bounds.top - 9 >= clip.y + clip.height) {
    if (!nearPane(preferred.center, 10) && !nearPane(opposite.center, 10)) return
  }
  const placement = options.allowedHandle?.('rotate') === false ? undefined : placeRotationHandle({
    bounds: { left: clip.x, top: clip.y, right: clip.x + clip.width, bottom: clip.y + clip.height },
    radius: 22, artworkRadius: 10, preferred, opposite, corners: outline, previousSide: options.previousSide,
    obstacles: [...resize.map(control => ({ ...control.center, radius: Math.hypot(control.width, control.height) / 2 })),
      { ...project(.5, .5), radius: 0 }, ...(options.obstacles ?? [])],
  }), offset = (point: Point, width: number) => ({ x: point.x - width / 2 * (Math.cos(angle) - Math.sin(angle)),
    y: point.y - width / 2 * (Math.sin(angle) + Math.cos(angle)) })
  return { outline, resize, angle, clip, rotation: placement ? { ...placement, controlCenter: offset(placement.center, 1), iconCenter: offset(placement.center, 1.25) } : undefined }
}

export function sheetDrawingControlPanes(geometry: SpreadsheetGeometry, viewport: GridViewport, frame: DrawingAffineGeometry,
  options: Omit<ControlOptions, 'previousSide'> & { previousSides?: Map<string, IRotationHandlePlacement['side']> } = {}): SheetDrawingControlPane[] {
  return sheetDrawingPaneLayouts(geometry, viewport, frame, true).flatMap(pane => {
    const key = `${pane.frozenX}:${pane.frozenY}`, controls = sheetDrawingControlLayout(pane.frame, pane.clip, { ...options, previousSide: options.previousSides?.get(key) })
    if (!controls) return []
    if (controls.rotation) options.previousSides?.set(key, controls.rotation.side)
    return [{ ...pane, controls }]
  })
}

/** BaseObject.isHit uses rectangular local bounds including centered stroke.
 * Scene.pick instead chooses the nearest control within 22px for touch. */
export function hitSheetDrawingControls(controls: SheetDrawingControls, point: Point, pointerType?: string): { handle: SheetDrawingHandle; cursor: string; distance: number } | undefined {
  if (!sheetDrawingPointInPane(point, controls.clip)) return
  let best: { handle: SheetDrawingHandle; cursor: string; distance: number } | undefined
  const accept = (handle: SheetDrawingHandle, center: Point, width: number, height: number, stroke: number, angle: number, cursor: string) => {
    const dx = point.x - center.x, dy = point.y - center.y, cosine = Math.cos(angle), sine = Math.sin(angle), distance = Math.hypot(dx, dy),
      hit = Math.abs(dx * cosine + dy * sine) <= width / 2 + stroke / 2 && Math.abs(-dx * sine + dy * cosine) <= height / 2 + stroke / 2
    if ((hit || pointerType === 'touch' && distance <= 22) && (!best || pointerType === 'touch' && distance < best.distance)) best = { handle, cursor, distance }
  }
  for (const control of [...controls.resize].reverse()) accept(control.handle, control.center, control.width, control.height, 1.5, control.angle, control.cursor)
  if (controls.rotation) accept('rotate', controls.rotation.controlCenter, 18, 18, 1, controls.angle, 'move')
  return best
}
export function hitSheetDrawingControlPanes(layouts: readonly SheetDrawingControlPane[], point: Point, pointerType?: string) {
  for (const layout of [...layouts].reverse()) { const hit = hitSheetDrawingControls(layout.controls, point, pointerType); if (hit) return { layout, ...hit } }
  return undefined
}

function roundedPoints(center: Point, width: number, height: number, radius: number, angle: number): Point[] {
  const points: Point[] = [], r = Math.max(0, Math.min(radius, width / 2, height / 2)), cosine = Math.cos(angle), sine = Math.sin(angle)
  for (let corner = 0; corner < 4; corner++) {
    const cx = (corner === 0 || corner === 3 ? 1 : -1) * (width / 2 - r), cy = (corner < 2 ? 1 : -1) * (height / 2 - r)
    for (let step = 0; step <= 8; step++) {
      const a = (corner + step / 8) * Math.PI / 2, x = cx + Math.cos(a) * r, y = cy + Math.sin(a) * r
      points.push({ x: center.x + x * cosine - y * sine, y: center.y + x * sine + y * cosine })
    }
  }
  return points
}

export function sheetDrawingControlCommands(controls: SheetDrawingControls, color: string, fill: string, showHandles = true): DrawCommand[] {
  const clip = controls.clip, commands: DrawCommand[] = editorOutlineCommands(controls.outline, color, 1, clip),
    grip = (center: Point, width: number, height: number, radius: number, stroke: number, angle: number) => commands.push(
      { kind: 'polygon', points: roundedPoints(center, width + stroke, height + stroke, radius + stroke / 2, angle), fill: color, clip },
      { kind: 'polygon', points: roundedPoints(center, width - stroke, height - stroke, radius - stroke / 2, angle), fill, clip })
  if (showHandles) {
    const rotation = controls.rotation
    if (rotation) {
      if (rotation.adjusted) {
        const { center, attachment } = rotation, t = Math.max(0, 1 - 9 / Math.max(1, Math.hypot(center.x - attachment.x, center.y - attachment.y)))
        commands.push({ kind: 'line', x1: attachment.x, y1: attachment.y, x2: attachment.x + (center.x - attachment.x) * t,
          y2: attachment.y + (center.y - attachment.y) * t, color, width: 1, clip })
      }
      grip(rotation.controlCenter, 18, 18, 9, 1, controls.angle)
      const cosine = Math.cos(controls.angle), sine = Math.sin(controls.angle), icon = (x: number, y: number) => {
        const dx = (x - 12) * 14 / 24, dy = (y - 12) * 14 / 24
        return { x: rotation.iconCenter.x + dx * cosine - dy * sine, y: rotation.iconCenter.y + dx * sine + dy * cosine }
      }, segment = (a: Point, b: Point) => commands.push({ kind: 'line', x1: a.x, y1: a.y, x2: b.x, y2: b.y, color, width: 1.25, lineCap: 'round', clip })
      let previous = icon(21, 12)
      for (let step = 1; step <= 24; step++) { const a = step * Math.PI * 1.5 / 24, next = icon(12 + Math.cos(a) * 9, 12 + Math.sin(a) * 9); segment(previous, next); previous = next }
      for (let step = 1; step <= 8; step++) {
        const t = step / 8, u = 1 - t, next = icon(u ** 3 * 12 + 3 * u ** 2 * t * 14.52 + 3 * u * t ** 2 * 16.93 + t ** 3 * 18.74,
          u ** 3 * 3 + 3 * u ** 2 * t * 3 + 3 * u * t ** 2 * 4 + t ** 3 * 5.74)
        segment(previous, next); previous = next
      }
      segment(previous, icon(21, 8)); segment(icon(21, 3), icon(21, 8)); segment(icon(21, 8), icon(16, 8))
    }
    for (const control of controls.resize) grip(control.center, control.width, control.height, control.radius, 1.5, control.angle)
  }
  return commands.map(command => ({ ...command, drawingOverlay: true }))
}
