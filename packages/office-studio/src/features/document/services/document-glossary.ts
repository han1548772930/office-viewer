import { DocBlockType, DocControlType } from '../../../domain/document-kinds'
import type { DocumentBlock, DocumentContentControl, DocumentGlossaryEntry, DocumentModel } from '../../../domain/model'
import { cloneModel } from '../../../domain/serialization'
import { executeDocumentCommand } from '../commands/document-commands'
import { documentContentControlSelectionForId } from '../controllers/content-control-interaction'
import { documentBlockHostForId } from '../model/document-block-host'
import { documentGlossaryEntries } from '../model/document-glossary'
import { blockHasNumbering, clearBlockNumbering } from '../model/document-numbering'
import { collapsedSelection, documentId, findDocumentBlock, runText, runsForTarget, sliceRuns } from '../model/document-model'
import { resolveDocumentContentControlBlocks } from '../model/content-control-block-range'
import { assertDocumentPermission, type DocumentPermissionContext } from '../permissions/document-permissions'
import { documentContentControlPermissionTargets } from '../permissions/content-control-permissions'
import { assertDocumentContentControlValueEditable, getDocumentContentControl, updateDocumentContentControl, type ContentControlPatch } from './content-controls'
import { documentModelForBlockHost } from './document-block-host'
import { assertDocumentRichClipboardBlocks } from './document-clipboard-payload'
import { copyDocumentBlocksForPaste } from './document-block-paste'
import { projectDocumentClipboardTextRanges } from './document-clipboard-ranges'
import { projectDocumentClipboardTokenSources } from './document-clipboard-source'

export type DocumentGlossaryEdit =
  | { kind: 'capture'; name: string }
  | { kind: 'rename'; entryId: string; name: string }
  | { kind: 'delete'; entryId: string }

const wordGalleries = [
  'placeholder', 'any', 'default', 'docParts', 'coverPg', 'eq', 'ftrs', 'hdrs', 'pgNum', 'tbls', 'watermarks',
  'autoTxt', 'txtBox', 'pgNumT', 'pgNumB', 'pgNumMargins', 'tblOfContents', 'bib', 'custQuickParts', 'custCoverPg',
  'custEq', 'custFtrs', 'custHdrs', 'custPgNum', 'custTbls', 'custWatermarks', 'custAutoTxt', 'custTxtBox',
  'custPgNumT', 'custPgNumB', 'custPgNumMargins', 'custTblOfContents', 'custBib', 'custom1', 'custom2', 'custom3', 'custom4', 'custom5',
]

function nativeGalleryName(value: string): string {
  const gallery = wordGalleries.find(candidate => galleryName(candidate) === galleryName(value))
  if (!gallery) throw new RangeError('保存部件需要 Word 支持的文档部件库名称。')
  return gallery
}

function glossaryEntryName(value: string): string {
  if (typeof value !== 'string' || !value.trim() || value.length > 4096 || /[\x00-\x1f]/.test(value)) {
    throw new TypeError('文档部件需要可保存的名称。')
  }
  return value.trim()
}

function assertGlossaryNameAvailable(entries: readonly DocumentGlossaryEntry[], entry: DocumentGlossaryEntry): void {
  const sameLibrary = documentGlossaryChoices(entries, { gallery: entry.gallery ?? 'docParts', category: entry.category ?? 'General' })
  if (sameLibrary.some(current => current.id !== entry.id && current.name.toLowerCase() === entry.name.toLowerCase())) {
    throw new RangeError('该文档部件库和类别中已有同名部件。')
  }
}

export function editDocumentGlossary(model: DocumentModel, controlId: string, edit: DocumentGlossaryEdit,
  permission: DocumentPermissionContext): void {
  const control = getDocumentContentControl(model, controlId)
  if (control?.type !== DocControlType.DocPartObj) throw new RangeError('文档部件控件已失效。')
  const entries = [...documentGlossaryEntries(model)]
  if (edit.kind === 'capture') {
    const host = documentBlockHostForId(model, control.blockRange?.blockIds[0] ?? control.blockId)
    const scope = host ? documentModelForBlockHost(model, host) : model
    const targets = documentContentControlPermissionTargets(scope, control, model)
    assertDocumentPermission(model.permissionRules ?? [], permission, 'view', targets)
    assertDocumentPermission(model.permissionRules ?? [], permission, 'copy', targets)
    const name = glossaryEntryName(edit.name)
    let blocks: DocumentBlock[]
    if (control.blockRange) blocks = resolveDocumentContentControlBlocks(scope, control.blockRange).blocks
    else {
      const source = findDocumentBlock(scope, control.blockId)
      if (!source) throw new RangeError('文档部件的段落已不存在。')
      const copy = cloneModel(source)
      if (control.startOffset !== 0 || control.endOffset !== runText(source.runs).length) {
        copy.type = 'paragraph'
        clearBlockNumbering(copy)
      }
      copy.runs = sliceRuns(copy.runs, control.startOffset, control.endOffset)
      const slices = [{ source, copy, start: control.startOffset, end: control.endOffset }]
      projectDocumentClipboardTextRanges(scope, slices)
      projectDocumentClipboardTokenSources(scope, slices)
      blocks = [copy]
    }
    assertDocumentRichClipboardBlocks(blocks)
    const entry = { id: documentId('glossary'), name, gallery: nativeGalleryName(control.docPart?.gallery?.trim() || 'Quick Parts'),
      category: control.docPart?.category?.trim() || 'General', blocks: copyDocumentBlocksForPaste(blocks, undefined, true) }
    assertGlossaryNameAvailable(entries, entry)
    entries.push(entry)
  } else {
    const index = entries.findIndex(entry => entry.id === edit.entryId)
    if (index < 0) throw new RangeError('要管理的文档部件已不存在。')
    if (edit.kind === 'delete') entries.splice(index, 1)
    else if (edit.kind === 'rename') {
      const entry = { ...entries[index]!, name: glossaryEntryName(edit.name) }
      if (entry.name === entries[index]!.name) return
      assertGlossaryNameAvailable(entries, entry)
      entries[index] = entry
    } else throw new TypeError('未知的文档部件库操作。')
  }
  model.metadata = { ...model.metadata, documentGlossaryEntries: entries, documentGlossaryModified: true }
}

const galleryNames: Record<string, string> = {
  autotxt: 'autotext',
  coverpg: 'coverpages',
  docparts: 'quickparts',
  eq: 'equations',
  ftrs: 'footers',
  hdrs: 'headers',
  pgnum: 'pagenumbers',
  textbox: 'txtbox',
  textboxes: 'txtbox',
  tbls: 'tables',
}

function galleryName(value?: string): string {
  const key = value?.trim().toLowerCase().replaceAll(/[\s_-]/g, '') ?? ''
  return Object.hasOwn(galleryNames, key) ? galleryNames[key]! : key
}

export function documentGlossaryChoices(entries: readonly DocumentGlossaryEntry[], filter: DocumentContentControl['docPart']): DocumentGlossaryEntry[] {
  const gallery = galleryName(filter?.gallery), category = filter?.category?.trim().toLowerCase()
  return entries.filter(entry => (!gallery || galleryName(entry.gallery ?? 'docParts') === gallery)
    && (!category || (entry.category ?? 'General').trim().toLowerCase() === category))
}

export function insertDocumentGlossaryEntry(model: DocumentModel, controlId: string, entryId: string,
  properties: ContentControlPatch, permission: DocumentPermissionContext): void {
  const control = getDocumentContentControl(model, controlId)
  if (!control || control.type !== DocControlType.DocPartObj) throw new RangeError('文档部件控件已删除或类型已更改。')
  assertDocumentContentControlValueEditable(model, controlId)
  const matches = documentGlossaryChoices(documentGlossaryEntries(model), properties.docPart ?? control.docPart)
    .filter(entry => entry.id === entryId)
  if (matches.length !== 1) throw new RangeError('部件库缺少当前类别中的唯一部件。')
  const entry = matches[0]!
  assertDocumentRichClipboardBlocks(entry.blocks)
  const host = documentBlockHostForId(model, control.blockRange?.blockIds[0] ?? control.tableRowRange?.tableId ?? control.blockId)
  const scope = () => host ? documentModelForBlockHost(model, host, true) : model
  const requireSelection = () => {
    const selection = documentContentControlSelectionForId(model, controlId, host)
    if (!selection) throw new RangeError('文档部件控件没有可用的编辑范围。')
    return selection
  }
  let selection = requireSelection()

  const [first] = entry.blocks
  const inline = entry.blocks.length === 1 && first?.type === DocBlockType.Paragraph && !blockHasNumbering(first)
    && !/[\r\n]/.test(runText(first.runs))
  if (!inline && !control.blockRange) {
    if (control.tableRowRange) throw new RangeError('文档部件需要可用的段落容器。')
    const split = { id: 'doc.command.insert-text', text: '\n', ...(host ? { host } : {}) } as const
    if (selection.focus.offset < runText(runsForTarget(scope(), selection.focus)).length) {
      executeDocumentCommand(model, collapsedSelection(selection.focus), split, permission)
      selection = requireSelection()
    }
    if (selection.anchor.offset > 0) {
      executeDocumentCommand(model, collapsedSelection(selection.anchor), split, permission)
      selection = requireSelection()
    }
    const point = selection.anchor, blockId = point.cellBlockId ?? point.blockId
    if (point.offset !== 0 || selection.focus.offset !== runText(runsForTarget(scope(), point)).length) {
      throw new RangeError('文档部件控件的段落边界已变化。')
    }
    updateDocumentContentControl(model, controlId, { placement: 'block', blockRange: { blockIds: [blockId] } })
    selection = requireSelection()
  }
  executeDocumentCommand(model, selection, {
    id: 'doc.command.paste-blocks', blocks: entry.blocks, activeContentControlId: controlId, isolateNumbering: true,
    ...(host ? { host } : {}),
  }, permission)
  updateDocumentContentControl(model, controlId, { ...properties, showingPlaceholder: false })
}
