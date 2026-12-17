import { DocBlockType } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentModel, DocumentParagraphStyle } from '../../../domain/model'
import { blockAtPoint, marksAtPoint, orderedSelection, runText, runsForTarget, sameTarget, selectionCollapsed, type DocumentSelection, type RunPatch } from '../model/document-model'
import { documentDefaultStyle } from '../model/document-default-style'
import { blockNumberingDefinition, blockNumberingId, clearBlockNumbering, cloneNumberingDefinition, type DocumentNumberingDefinition } from '../model/document-numbering'
import { documentTableSelectedTextTargets } from '../model/document-table-selection'

type CharacterFormat = Required<Pick<RunPatch, 'fontFamily' | 'eastAsiaFontFamily' | 'fontSize' | 'color' | 'bold' | 'italic' | 'underline' | 'strike' | 'verticalAlign' | 'highlight'>>
interface ParagraphFormat {
  type: DocumentBlock['type']; level: number; style: DocumentParagraphStyle; namedStyle?: string; list?: DocumentBlock['list']; checklistId?: string; numbering?: DocumentNumberingDefinition; numberingId?: string
}
export interface DocumentPainterFormat { text: CharacterFormat; paragraph?: ParagraphFormat }

function characterFormat(marks: RunPatch): CharacterFormat {
  // Copy only appearance. Hyperlinks, field codes and annotation metadata belong to the target.
  return { fontFamily: marks.fontFamily ?? 'Aptos', eastAsiaFontFamily: marks.eastAsiaFontFamily ?? marks.fontFamily ?? 'Aptos', fontSize: marks.fontSize ?? 11, color: marks.color ?? '#1f2937',
    bold: marks.bold ?? false, italic: marks.italic ?? false, underline: marks.underline ?? false, strike: marks.strike ?? false,
    highlight: marks.highlight ?? '', verticalAlign: marks.verticalAlign ?? 'baseline' }
}

export function clearDocumentFormat(model?: DocumentModel): DocumentPainterFormat {
  const defaults = documentDefaultStyle(model)
  return { text: characterFormat(defaults.text), paragraph: { type: 'paragraph', level: 0, style: { ...defaults.paragraph } } }
}

export function captureDocumentFormat(model: DocumentModel, selection: DocumentSelection): DocumentPainterFormat | undefined {
  const tableTargets = selection.tableSelection ? documentTableSelectedTextTargets(model, selection.tableSelection) : undefined
  if (tableTargets && !tableTargets.length) return
  const { start, end } = tableTargets ? { start: { ...tableTargets[0]!, offset: 0 }, end: { ...tableTargets.at(-1)!, offset: runText(runsForTarget(model, tableTargets.at(-1)!)).length } } : orderedSelection(model, selection)
  const block = blockAtPoint(model, start)
  if (!block || !['paragraph', 'heading', 'quote', 'numbered', 'bullet', 'checklist'].includes(block.type)) return
  // marksAtPoint reads the preceding character; a non-empty selection samples the first selected one.
  const text = characterFormat(marksAtPoint(model, { ...start, offset: start.offset + (selectionCollapsed(selection) ? 0 : 1) }))
  if (sameTarget(start, end)) return { text }
  const numbering = blockNumberingDefinition(block)
  return { text, paragraph: { type: block.type, level: block.level, style: { ...block.style },
    list: block.list && { ...block.list },
    numbering: numbering && cloneNumberingDefinition(numbering), numberingId: blockNumberingId(block),
    namedStyle: typeof block.metadata.namedStyleType === 'string' ? block.metadata.namedStyleType : undefined, checklistId: block.checklist?.listId } }
}

/** Like the upstream word-boundary lookup, try the caret first and the preceding character second. */
export function documentPainterTarget(model: DocumentModel, selection: DocumentSelection): DocumentSelection | undefined {
  if (!selectionCollapsed(selection)) return selection
  const point = selection.focus, text = runText(runsForTarget(model, point))
  const word = documentFormattingWordRange(text, point.offset)
  if (word) return { anchor: { ...point, offset: word.start }, focus: { ...point, offset: word.end } }
}

export function documentFormattingWordRange(text: string, offset: number): { start: number; end: number } | undefined {
  const segments = typeof Intl.Segmenter === 'function' ? new Intl.Segmenter(undefined, { granularity: 'word' }).segment(text) : undefined
  for (const at of [offset, offset - 1]) {
    if (at < 0 || at >= text.length) continue
    const segment = segments?.containing(at)
    const word = segments ? (segment?.isWordLike ? { start: segment.index, length: segment.segment.length } : undefined)
      : Array.from(text.matchAll(/[\p{L}\p{N}\p{M}_]+/gu), match => ({ start: match.index!, length: match[0].length })).find(word => at >= word.start && at < word.start + word.length)
    if (word) return { start: word.start, end: word.start + word.length }
  }
}

export function applyPainterParagraph(block: DocumentBlock, format: ParagraphFormat) {
  block.style = { ...format.style }
  block.type = format.type
  block.level = format.level
  clearBlockNumbering(block)
  if (format.list) block.list = { ...format.list }
  if (format.numbering) block.metadata.numberingDefinition = cloneNumberingDefinition(format.numbering)
  if (format.numberingId) block.metadata.numberingListId = format.numberingId
  if (format.namedStyle === undefined) delete block.metadata.namedStyleType
  else block.metadata.namedStyleType = format.namedStyle
  if (format.type === DocBlockType.Checklist && format.checklistId) block.checklist = { listId: format.checklistId, checked: block.checklist?.checked ?? false }
  else delete block.checklist
}
