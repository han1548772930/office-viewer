import { createDocumentDefaultStyle, type DocumentModel } from '../../../domain/model'
import { marksAtPoint, runText, runsForTarget, selectionCollapsed, type DocumentSelection, type RunPatch } from './document-model'

/** Fixed Univer Docs FontSizeSelectorMenuItemFactory upper bound, in points. */
export const DOCUMENT_MAX_FONT_SIZE = 400

export type DocumentFontSizeDirection = -1 | 1

export function assertDocumentFontSizeDirection(direction: unknown): asserts direction is DocumentFontSizeDirection {
  if (direction !== -1 && direction !== 1) throw new TypeError('字号调整方向必须为 -1 或 1。')
}

/** ONLYOFFICE Word sdk-all.js Hp (9.4.0 build 129), adapted to typed model values.
 * The step ladder intentionally differs from the font-size picker presets. */
export function documentNextFontSize(size: number, direction: DocumentFontSizeDirection): number {
  assertDocumentFontSizeDirection(direction)
  if (!Number.isFinite(size) || size <= 0) throw new RangeError('当前字号必须是大于 0 的有限数值。')
  const steps = [8, 9, 10, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72]
  if (direction === 1) {
    if (size < 8) return size >= 7 ? 8 : Math.floor(size + 1)
    if (size >= 72) return Math.min(DOCUMENT_MAX_FONT_SIZE, 10 * Math.floor(size / 10 + 1))
    return steps.find(value => value > size)!
  }
  if (size <= 8) return Math.max(Math.floor(size - 1), 1)
  if (size > 72) return size <= 80 ? 72 : 10 * Math.floor(Math.ceil(size / 10) - 1)
  return [...steps].reverse().find(value => value < size)!
}

export function documentFontSizePatch(size: number, direction: DocumentFontSizeDirection): RunPatch {
  return { fontSize: documentNextFontSize(size, direction) }
}

/** ONLYOFFICE applies a caret step to the enclosing word only inside the word.
 * A boundary caret retains its location and changes subsequent typing marks. */
export function documentFontSizeWordRange(text: string, offset: number): { start: number; end: number } | undefined {
  for (const segment of new Intl.Segmenter(undefined, { granularity: 'word' }).segment(text)) {
    const end = segment.index + segment.segment.length
    if (segment.isWordLike && segment.index < offset && offset < end) return { start: segment.index, end }
  }
}

export function documentFontSizeSelection(model: DocumentModel, selection: DocumentSelection): DocumentSelection {
  if (!selectionCollapsed(selection)) return selection
  const point = selection.focus, range = documentFontSizeWordRange(runText(runsForTarget(model, point)), point.offset)
  return range ? { anchor: { ...point, offset: range.start }, focus: { ...point, offset: range.end } } : selection
}

export function documentFontSizeTypingPatch(model: DocumentModel, selection: DocumentSelection,
  direction: DocumentFontSizeDirection, pending: RunPatch = {}): RunPatch {
  const size = pending.fontSize ?? marksAtPoint(model, selection.focus).fontSize ?? (model.defaultStyle ?? createDocumentDefaultStyle()).text.fontSize
  return documentFontSizePatch(size, direction)
}
