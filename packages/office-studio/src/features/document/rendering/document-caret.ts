import type { LineCommand, RenderRect } from '../../../rendering/contracts'
import { editorCaretCommand } from '../../../rendering/editor-outline.ts'

/** A rotated insertion line is anchored at its top edge in physical space. */
export function documentCaretCommand(bounds: RenderRect, width: number, color: string, vertical: boolean, clip?: RenderRect): LineCommand {
  if (!vertical) return editorCaretCommand(bounds, width, color, clip)
  const y = bounds.y + width / 2
  return { kind: 'line', x1: bounds.x, x2: bounds.x + bounds.width, y1: y, y2: y, color, width, pixelSnap: true, clip }
}
