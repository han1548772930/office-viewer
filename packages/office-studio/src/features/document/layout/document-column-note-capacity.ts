import type { LayoutFlowLocation, LayoutPage } from './document-layout-types'

interface ColumnNoteFrame {
  page: LayoutPage; location: LayoutFlowLocation; top: number; x: number; width: number; height: number
}
const frameKey = (frame: ColumnNoteFrame) => JSON.stringify([frame.page.index, frame.location.sectionId,
  frame.location.sectionFragment, frame.location.column, frame.top, frame.x, frame.width, frame.height])

/** A full-width notice is placed only after every independent sibling's
 * actual source fragment. Trial output can discover a later sibling ending;
 * the next owned replay places the shared decoration after that ending. */
export class DocumentColumnNoteCapacity {
  private readonly endings = new Map<string, number>()
  private revision = 0

  get version(): number { return this.revision }
  requiredBottom(frame: ColumnNoteFrame): number { return frame.top + (this.endings.get(frameKey(frame)) ?? 0) }

  observe(frame: ColumnNoteFrame, usedHeight: number, committedBottom: number | undefined): void {
    if (!Number.isFinite(usedHeight) || usedHeight < 0) throw new RangeError('兄弟栏注释容量必须为非负有限值。')
    if (committedBottom === undefined || frame.top + usedHeight <= committedBottom + 1e-6) return
    const key = frameKey(frame), previous = this.endings.get(key) ?? 0
    if (usedHeight <= previous + 1e-6) return
    this.endings.set(key, usedHeight); this.revision++
  }
}
