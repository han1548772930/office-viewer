import { DocDrawingKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import type { DocumentDrawingPosition, DocumentDrawingRef } from '../../../domain/document-shapes'
import type { DocumentDrawingCommand, DocumentDrawingPositionInput } from '../commands/document-drawing-commands'
import type { DocumentLayout } from '../layout/document-layout-types'
import { documentImageEntries } from '../images/document-image-model'
import { drawingAffineBounds } from '../../../domain/drawing-affine'
import { drawingRefKey } from '../../drawing-groups/drawing-group-model'
import type { DocumentCanvasDrawing } from './document-drawing-canvas'

type DrawingKeyboardEvent = Pick<KeyboardEvent, 'key' | 'ctrlKey' | 'metaKey' | 'altKey' | 'shiftKey' | 'isComposing' | 'keyCode' | 'defaultPrevented'>
export type DocumentDrawingKeyAction = { kind: 'escape' | 'remove' | 'edit' | 'group' | 'ungroup' | 'blocked' }
  | { kind: 'move'; x: number; y: number }
/** Fixed Univer 6a0969cc: docs-drawing-ui drawing.shortcut.ts and move-drawings.command.ts.
 * Ordinary arrows move two document units. Retain the existing Shift ten-unit extension.
 * Modified drawing keys are consumed by the object owner, never by body text. */
export function documentDrawingKeyAction(event: DrawingKeyboardEvent): DocumentDrawingKeyAction | undefined {
  if (event.defaultPrevented || event.isComposing || event.keyCode === 229) return
  const command = event.ctrlKey || event.metaKey, key = event.key.toLowerCase()
  if (key === 'escape') return { kind: !command && !event.altKey ? 'escape' : 'blocked' }
  if (command && !event.altKey && key === 'g') return { kind: event.shiftKey ? 'ungroup' : 'group' }
  if (key === 'delete' || key === 'backspace' || key === 'enter')
    return { kind: command || event.altKey || event.shiftKey ? 'blocked' : key === 'enter' ? 'edit' : 'remove' }
  const delta = ({ ArrowLeft: [-1, 0], ArrowRight: [1, 0], ArrowUp: [0, -1], ArrowDown: [0, 1] } as Record<string, [number, number]>)[event.key]
  if (delta) {
    if (command || event.altKey) return { kind: 'blocked' }
    const step = event.shiftKey ? 10 : 2
    return { kind: 'move', x: delta[0] * step, y: delta[1] * step }
  }
  if (key === 'home' || key === 'end') return { kind: 'blocked' }
}

/** Use current author offsets for key repeat while the physical layout catches up.
 * Alignment/percent offsets resolve from the current real page only on the moved axis.
 * Inline objects keep their flow and remain selected. One mixed command owns all positions. */
export function documentDrawingNudgeCommand(model: DocumentModel, layout: DocumentLayout, objects: readonly DocumentCanvasDrawing[],
  refs: readonly DocumentDrawingRef[], x: number, y: number): DocumentDrawingCommand | undefined {
  if (!Number.isFinite(x) || !Number.isFinite(y) || !x && !y) throw new RangeError('绘图键盘位移无效。')
  if (!refs.length || refs.length > 1000 || new Set(refs.map(drawingRefKey)).size !== refs.length) throw new RangeError('绘图选区无效。')
  const images = new Map(documentImageEntries(model).map(entry => [entry.imageId, entry.image])), positions: DocumentDrawingPositionInput[] = []
  for (const ref of refs) {
    const object = objects.find(object => drawingRefKey(object.ref) === drawingRefKey(ref))
    if (!object || object.groupId || !layout.pages[object.page]) throw new RangeError('绘图缺少当前真实物理排版。')
    const placement = ref.kind === DocDrawingKind.Image ? images.get(ref.id) : ref.kind === DocDrawingKind.Shape ? model.shapes?.find(shape => shape.id === ref.id)?.placement
      : ref.kind === DocDrawingKind.Chart ? model.charts?.find(chart => chart.id === ref.id)?.placement : model.drawingState?.groups.find(group => group.id === ref.id)?.placement
    if (!placement) throw new RangeError('绘图排版来源已失效。')
    if ((placement.wrappingStyle ?? 'inline') === 'inline') continue
    const page = layout.pages[object.page]!, bounds = drawingAffineBounds(object.geometry)
    const moved = (axis: DocumentDrawingPosition | undefined, offset: number, delta: number): DocumentDrawingPosition =>
      axis?.align === undefined && axis?.percent === undefined && typeof axis?.posOffset === 'number'
        ? { relativeFrom: axis.relativeFrom, posOffset: axis.posOffset + delta } : { relativeFrom: 0, posOffset: offset + delta }
    positions.push({ ref: { ...ref }, ...(x ? { positionH: moved(placement.positionH, bounds.left - page.x, x) } : {}),
      ...(y ? { positionV: moved(placement.positionV, bounds.top - page.y, y) } : {}) })
  }
  return positions.length ? { id: 'doc.command.transform-drawings', selection: positions.map(item => item.ref),
    transform: { a: 1, b: 0, c: 0, d: 1, e: 0, f: 0 }, positions } : undefined
}
