import type { DocumentModel, DocumentColumnGroup } from '../../../domain/model'
import { cloneDocumentSelection } from '../model/document-table-selection'
import { documentInputLocation, sameDocumentInputLocation, cloneDocumentInputSession, type DocumentInputSession } from '../model/document-input-session'
import { sameDocumentBlockHost, type DocumentAuxiliaryBlockHost } from '../model/document-block-host'
import type { DocumentSelection } from '../model/document-model'
import type { DocumentStructureCommand } from '../commands/document-structure-commands'
import type { LayoutContainerDecoration, LayoutRect } from '../layout/document-layout-types'
import { documentColumnWidths } from '../layout/document-structural-layout'

// At small scales a clamped CSS button can cover the drawing and its resize
// handles. Keep the normal gutter when possible and use existing Canvas bounds.
export function documentParagraphToolLeft(left: number, top: number, height: number, viewportWidth: number,
  drawings: readonly LayoutRect[], offset: { x: number; y: number }, scale: number): number {
  const grip = 12, button = 28, inset = 4, handles = 8
  const occupied: { start: number; end: number }[] = []
  for (const drawing of drawings) {
    const y = offset.y + drawing.y * scale
    if (y - handles >= top + height || y + drawing.height * scale + handles <= top) continue
    const x = offset.x + drawing.x * scale
    occupied.push({ start: x - handles - button, end: x + drawing.width * scale + handles + grip })
  }
  let next = left
  for (const { start, end } of occupied.sort((a, b) => a.start - b.start)) {
    if (next <= start) break
    if (next < end) next = end
  }
  return next + button <= viewportWidth - inset ? next : left
}

export interface DocumentStructuredCanvasTarget {
  source: DocumentModel
  selection: DocumentSelection
  host?: DocumentAuxiliaryBlockHost
  inputSession?: DocumentInputSession
  standaloneSnapshot?: string
  userId?: string
}
export interface DocumentStructuredCanvasCommandRequest extends DocumentStructuredCanvasTarget {
  command: DocumentStructureCommand
  /** Transient overlay acknowledgements must never be included in the content payload. */
  keepOpen?: boolean
  onResult?: (accepted: boolean) => void
}
export interface DocumentStructuredCanvasOperationRequest extends DocumentStructuredCanvasTarget { id: string; params?: unknown }

export function captureDocumentStructuredCanvasTarget(source: DocumentModel, selection: DocumentSelection,
  host?: DocumentAuxiliaryBlockHost, inputSession?: DocumentInputSession, userId?: string): DocumentStructuredCanvasTarget {
  return { source, selection: cloneDocumentSelection(selection), ...(host ? { host: { ...host } } : {}),
    ...(inputSession ? { inputSession: cloneDocumentInputSession(inputSession) } : { standaloneSnapshot: JSON.stringify(source) }),
    ...(userId === undefined ? {} : { userId }) }
}

export function documentStructuredCanvasTargetCurrent(target: DocumentStructuredCanvasTarget, current: {
  source: DocumentModel; selection: DocumentSelection; host?: DocumentAuxiliaryBlockHost; session?: DocumentInputSession; requireSession?: boolean; disabled?: boolean
}): boolean {
  if (current.disabled || target.source !== current.source || !sameDocumentBlockHost(target.host, current.host)
    || !sameDocumentInputLocation(documentInputLocation(target.selection, undefined, target.host), documentInputLocation(current.selection, undefined, current.host))) return false
  const captured = target.inputSession, session = current.session
  if (!captured) return !current.requireSession && !session && target.standaloneSnapshot === JSON.stringify(current.source)
  return !!captured.valid && !!session?.valid && captured.generation === session.generation && captured.modelRevision === session.modelRevision
    && sameDocumentInputLocation(captured.location, session.location)
}

export interface DocumentColumnResizeResult { widthRatios: number[]; widths: number[]; guideX: number }
/** Resolve source weights into width units before applying a drag to adjacent columns. */
export function resizeDocumentColumnBoundary(group: DocumentColumnGroup, container: LayoutContainerDecoration,
  index: number, deltaX: number): DocumentColumnResizeResult | undefined {
  const geometry = container.columnGroup
  if (!geometry || geometry.stacked || !Number.isFinite(deltaX) || !Number.isSafeInteger(index) || index < 0 || index >= group.columns.length - 1
    || geometry.columnIds.length !== group.columns.length || geometry.columnIds.some((id, position) => id !== group.columns[position]?.id)) return undefined
  const count = group.columns.length, gap = Math.max(0, group.gap)
  const content = Math.max(0, container.width - gap * (count - 1))
  const weights = group.columns.map(column => column.widthRatio)
  const sum = weights.reduce((total, value) => total + value, 0)
  if (!content || !Number.isFinite(sum) || sum <= 0) return undefined
  const ratios = weights.map(weight => content * weight / sum)
  const left = ratios[index]!, pairWidth = left + ratios[index + 1]!
  const low = Math.min(pairWidth, Math.max(0, group.columns[index]!.minWidth ?? 0))
  const high = Math.max(low, pairWidth - Math.max(0, group.columns[index + 1]!.minWidth ?? 0))
  const desired = Math.min(high, Math.max(low, left + deltaX))
  // The mutation accepts only strictly positive widths, even when no minimum is specified.
  if (desired <= 0 || desired >= pairWidth) return undefined
  ratios[index] = desired
  ratios[index + 1] = pairWidth - desired
  const widths = documentColumnWidths({ ...group, columns: group.columns.map((column, position) => ({ ...column, widthRatio: ratios[position]! })) }, container.width).widths
  const guideX = container.x + widths.slice(0, index + 1).reduce((total, width) => total + width, 0) + gap * (index + 0.5)
  return { widthRatios: ratios, widths, guideX }
}

export function documentColumnResizeLabels(widths: readonly number[]): number[] {
  if (!widths.length || widths.some(width => !Number.isFinite(width) || width < 0)) return []
  const total = widths.reduce((sum, width) => sum + width, 0)
  if (total <= 0) return []
  const percentages = widths.map(width => Math.round(100 * width / total))
  percentages[percentages.length - 1]! += 100 - percentages.reduce((sum, value) => sum + value, 0)
  return percentages
}

/** Split overlapping hit bands midway, with the earlier separator winning ties. */
export function documentColumnResizeBands(container: LayoutContainerDecoration) {
  const geometry = container.columnGroup
  if (!geometry || geometry.stacked) return []
  let cursor = container.x
  const centers = geometry.widths.slice(0, -1).map(width => {
    cursor += width + geometry.gap
    return cursor - geometry.gap / 2
  })
  const clip = container.clip
  const top = Math.max(container.y, clip?.y ?? container.y)
  const bottom = Math.min(container.y + Math.max(container.height, 72), clip ? clip.y + clip.height : Infinity)
  return centers.flatMap((x, index) => {
    const left = Math.max(x - 6, index ? (centers[index - 1]! + x) / 2 : -Infinity, clip?.x ?? -Infinity)
    const right = Math.min(x + 6, index + 1 < centers.length ? (centers[index + 1]! + x) / 2 : Infinity, clip ? clip.x + clip.width : Infinity)
    if (bottom <= top || right <= left || x < left || x > right) return []
    return [{ container, index, x, left, top, width: right - left, height: bottom - top }]
  })
}
