import type { DocumentBlock, DocumentModel } from '../../../domain/model'
import { readOfficeEmbeddedDocBlock } from '../../../domain/office-embedded-anchor'
import { codeBlockData } from '../code-blocks/code-blocks'
import { applyListNestingLevel, blockListLevel, blockListPreset, listKind, presetNumberingDefinition, type ListPreset } from '../model/document-lists'
import { DOCUMENT_NAMED_PARAGRAPH_STYLES, applyNamedParagraphStyle, blockAtPoint, documentBlockAncestry, documentId,
  findDocumentBlockContainer, runText, selectionCollapsed, type DocumentNamedParagraphStyle, type DocumentSelection } from '../model/document-model'
import { documentContentControlContainsSelection } from '../model/content-control-table-rows'
import { documentRunHasNoteReference } from '../model/document-note-reference'
import { blockHasNumbering, blockNumberingDefinition, blockNumberingId, clearBlockNumbering, copyBlockNumbering } from '../model/document-numbering'
import type { DocumentPermissionContext } from '../permissions/document-permissions'
import { documentTextFormattingState } from './document-text-formatting'
import { replaceSelectionText, type DocumentTextReplacementOptions } from './document-text-replacement'

export type DocumentInputAutoFormatTrigger = 'space' | 'enter'

const QUICK_LISTS = {
  '1.': 'ORDER_LIST', 'a)': 'ORDER_LIST_QUICK_2', 'a.': 'ORDER_LIST_QUICK_3', 'i.': 'ORDER_LIST_QUICK_4',
  'A.': 'ORDER_LIST_3', 'I.': 'ORDER_LIST_QUICK_6', '01.': 'ORDER_LIST_5', '*': 'BULLET_LIST',
} as const satisfies Record<string, ListPreset>
const QUICK_HEADINGS = {
  '#': 'heading1', '##': 'heading2', '###': 'heading3', '####': 'heading4', '#####': 'heading5',
} as const satisfies Record<string, DocumentNamedParagraphStyle>

function lookup<T extends Record<string, string>>(items: T, key: string): T[keyof T] | undefined {
  return Object.hasOwn(items, key) ? items[key as keyof T] : undefined
}

function applyQuickList(model: DocumentModel, block: DocumentBlock, preset: ListPreset, depth: number): void {
  const siblings = findDocumentBlockContainer(model, block.id), index = siblings?.indexOf(block) ?? -1
  const neighbor = index < 0 ? undefined : [siblings?.[index - 1], siblings?.[index + 1]].find(candidate => candidate
    && blockListPreset(candidate) === preset && (preset !== 'ORDER_LIST_QUICK_6' || blockNumberingDefinition(candidate)?.levels.find(level => level.ilvl === 0)?.format === 'upperLetter'))
  const style = DOCUMENT_NAMED_PARAGRAPH_STYLES[block.metadata.namedStyleType as DocumentNamedParagraphStyle]
  const heading = block.type === 'heading' || !!style?.level
  clearBlockNumbering(block)
  delete block.checklist
  block.type = heading ? 'heading' : listKind(preset)
  block.level = heading ? style?.level || block.level : depth
  if (neighbor) copyBlockNumbering(neighbor, block)
  block.list = { id: (neighbor && blockNumberingId(neighbor)) ?? documentId('list'), preset }
  if (!neighbor && preset === 'ORDER_LIST_QUICK_6') {
    // v1.6.0 maps the I. shorthand to an uppercase-letter first level. Do not
    // reinterpret existing Roman lists made through the standalone preset API.
    const definition = presetNumberingDefinition(preset)
    definition.levels[0]!.format = 'upperLetter'
    block.metadata.numberingDefinition = definition
  }
  const level = Math.min(blockListLevel(block).maximum, depth)
  if (heading) block.metadata.numberingLevel = level
  else block.level = level
  delete block.style.indentFirstLine
}

/** Input-only conversions. Prefix deletion and paragraph mutation share the caller's draft/history. */
export function applyDocumentInputAutoFormat(model: DocumentModel, selection: DocumentSelection, insertion: string,
  trigger: DocumentInputAutoFormatTrigger | undefined, context: DocumentPermissionContext, controlEdit: DocumentTextReplacementOptions): DocumentSelection | undefined {
  if ((trigger !== 'space' || insertion !== ' ') && (trigger !== 'enter' || insertion !== '\n')) return
  if (!selectionCollapsed(selection)) return
  const point = selection.focus, block = blockAtPoint(model, point)
  if (!block || !['paragraph', 'heading', 'bullet', 'numbered', 'checklist', 'quote'].includes(block.type)
    || readOfficeEmbeddedDocBlock(block.metadata) || block.metadata.officeNumberingMarker
    || block.runs.some(documentRunHasNoteReference)) return
  const text = runText(block.runs), depth = blockHasNumbering(block) ? blockListLevel(block).index : 0
  if (trigger === 'enter') {
    if (text || point.offset !== 0 || !blockHasNumbering(block)) return
  }
  const prefix = trigger === 'space' && point.offset > 0 && point.offset <= text.length ? text.slice(0, point.offset) : ''
  const preset = lookup(QUICK_LISTS, prefix), heading = lookup(QUICK_HEADINGS, prefix)
  if (trigger === 'space' && !preset && !heading) return
  if (documentBlockAncestry(model, block.id)?.some(candidate => candidate.type === 'code' || !!codeBlockData(candidate))) return

  const start = { ...point, offset: 0 }
  const paragraph = { anchor: start, focus: { ...point, offset: text.length } }
  // Do not widen an allowed input into a disallowed paragraph formatting mutation.
  if (!documentTextFormattingState(model, paragraph, context).available) return
  if (trigger === 'enter') {
    if (depth > 0) applyListNestingLevel(block, depth - 1, true)
    else {
      clearBlockNumbering(block)
      delete block.checklist
      if (['bullet', 'numbered', 'checklist'].includes(block.type)) {
        const named = DOCUMENT_NAMED_PARAGRAPH_STYLES[block.metadata.namedStyleType as DocumentNamedParagraphStyle]
        block.type = named?.level ? 'heading' : 'paragraph'
        block.level = named?.level ?? 0
      }
    }
    delete block.metadata.html
    return selection
  }
  const marker = { anchor: start, focus: point }
  if (controlEdit.activeControlId && !model.contentControls?.some(control => control.id === controlEdit.activeControlId
    && documentContentControlContainsSelection(model, control, marker))) return
  const result = replaceSelectionText(model, marker, '', undefined, controlEdit)
  if (preset) applyQuickList(model, block, preset, depth)
  else if (heading) applyNamedParagraphStyle(block, heading)
  return result
}
