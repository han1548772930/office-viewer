import type { OfficeStudio } from '../../api/office-studio'
import type { CellRange, DocumentBlock, DocumentModel, SpreadsheetSheet, WorkbookModel } from '../../domain/model'
import { cloneModel } from '../../domain/serialization'
import { OFFICE_OLE_RESOURCE, OfficeOleError, oleRecord, readOfficeOleOccurrence, type OfficeOleFile } from '../../domain/office-ole-attachment'
import { OFFICE_EMBEDDED_DOC_BLOCK, OFFICE_EMBEDDED_DOC_INLINE, OFFICE_EMBEDDED_SHEET_DRAWING, readOfficeEmbeddedAnchor } from '../../domain/office-embedded-anchor'
import { officeServerPluginForUnit } from '../collaboration/office-server-plugin'
import { readOfficeEmbedResource } from '../embedding/office-embed-model'
import { officeEmbeddedSnapshotModel, officeEmbedStoredAnchor, writeOfficeEmbeddedSnapshotModel } from '../embedding/office-embed-storage'
import { captureOfficeEmbedSnapshot } from '../embedding/office-embed-runtime'
import { documentEmbeddedCarriersInBlocks } from '../document/services/document-embedded-carriers'
import { documentBlockChildContainers, visitDocumentBlocks } from '../document/model/document-structural-blocks'
import { DOCUMENT_RICH_CLIPBOARD_ATTRIBUTE, assertDocumentRichClipboardBlocks } from '../document/services/document-clipboard-payload'
import type { DocumentClipboardData } from '../document/services/document-clipboard'
import type { SheetClipboardSnapshot } from '../sheet-workbench/sheet-clipboard-types'
import { OFFICE_OLE_CLIPBOARD_FILES } from './office-ole-copy'
import { mergeOfficeOleFileDirectory } from './office-ole-resource'
import { prepareOfficeOleModel, prepareOfficeOleResource, type OfficeOleAttachmentIo } from './office-ole-io'
import { officeOleServerIo } from './office-ole-online'
import { sheetShapeDrawingGeometry, sheetShapeFrame } from '../sheet-shapes/sheet-shape-placement'
import { drawingAffineBounds } from '../../domain/drawing-affine'
import { GRID_HEADER_HEIGHT, GRID_HEADER_WIDTH } from '../../rendering/spreadsheet/layout'
import { sheetClipboardBoundsContain, sheetClipboardObjectAxes, sheetClipboardRangeBounds } from '../sheet-workbench/sheet-clipboard-object-geometry'

/** Capture reader ownership once; authenticated readers remain usable after
 * the source Unit closes, but cannot change during a clipboard operation. */
export function officeOleClipboardIo(studio: OfficeStudio, unitId: string, assertCurrent: () => void): OfficeOleAttachmentIo | undefined {
  const configured = studio.oleOptions.attachmentIo, plugin = configured ? undefined : officeServerPluginForUnit(studio.authority, unitId)
  const session = plugin?.session(unitId), io = configured ?? officeOleServerIo(studio, unitId), userId = studio.currentUserId
  if (!io) return
  const current = () => {
    assertCurrent()
    if (studio.isDisposed || studio.currentUserId !== userId || studio.oleOptions.attachmentIo !== configured
      || plugin && (officeServerPluginForUnit(studio.authority, unitId) !== plugin || plugin.session(unitId) !== session))
      throw new OfficeOleError('OLE_CONNECTION_CHANGED', '复制附件时读取服务或认证身份已更换。')
  }
  return { read: async (reference, signal) => { current(); const bytes = await io.read(reference, signal); current(); return bytes },
    upload: async (file, target, signal) => { current(); const reference = await io.upload(file, target, signal); current(); return reference } }
}
function remote(value: unknown): boolean {
  const files = oleRecord(oleRecord(value)?.files)
  return !!files && Object.values(files).some(value => oleRecord(value)?.dataBase64 === undefined && oleRecord(value)?.data === undefined)
}
function metadataNeedsPreparation(metadata: Record<string, unknown>): boolean {
  for (const key of [OFFICE_EMBEDDED_DOC_BLOCK, OFFICE_EMBEDDED_DOC_INLINE, OFFICE_EMBEDDED_SHEET_DRAWING]) {
    const anchor = readOfficeEmbeddedAnchor(metadata[key])
    if (anchor) for (const field of ['snapshot', 'originalSnapshot'] as const) {
      const snapshot = anchor[field]
      if (snapshot && modelNeedsPreparation(officeEmbeddedSnapshotModel(snapshot))) return true
    }
  }
  return false
}
function modelNeedsPreparation(model: WorkbookModel | DocumentModel, path = new Set<string>(), depth = 0): boolean {
  if (depth > 32 || !model.id || path.has(model.id)) throw new OfficeOleError('OLE_MODEL_CYCLE', '附件复制包含循环或超过嵌套预算。')
  if (remote(model.metadata?.[OFFICE_OLE_RESOURCE])) return true
  const nested = new Set(path); nested.add(model.id)
  for (const descriptor of Object.values(readOfficeEmbedResource(model).embeds)) {
    if (descriptor.lifecycle === 'soft-deleted') continue
    const anchor = officeEmbedStoredAnchor(model, descriptor)
    if (anchor) for (const field of ['snapshot', 'originalSnapshot'] as const) {
      const snapshot = anchor[field]
      if (snapshot && modelNeedsPreparation(officeEmbeddedSnapshotModel(snapshot), nested, depth + 1)) return true
    }
  }
  return false
}
/** A live embedded child can acquire remote files after its stored snapshot.
 * Select the asynchronous path by actual object footprint, without copying cells. */
export function sheetRangeHasOleClipboardDependencies(workbook: WorkbookModel, sheet: SpreadsheetSheet, range: CellRange): boolean {
  const shapes = (sheet.shapes ?? []).filter(shape => shape.metadata?.[OFFICE_EMBEDDED_SHEET_DRAWING] !== undefined || readOfficeOleOccurrence(shape.metadata))
  if (!shapes.length) return false
  const bounds = sheetClipboardRangeBounds(workbook, sheet, range), axes = sheetClipboardObjectAxes(workbook, sheet)
  return shapes.some(shape => {
    const frame = sheetShapeFrame(shape, axes)
    if (frame.width <= 0 || frame.height <= 0) return false
    const footprint = drawingAffineBounds(sheetShapeDrawingGeometry(shape, axes))
    return sheetClipboardBoundsContain(bounds, { ...footprint, left: footprint.left + GRID_HEADER_WIDTH, top: footprint.top + GRID_HEADER_HEIGHT })
  })
}
async function prepareMetadata(metadata: Record<string, unknown>, io: OfficeOleAttachmentIo | undefined, signal: AbortSignal | undefined, assertCurrent: () => void): Promise<void> {
  for (const key of [OFFICE_EMBEDDED_DOC_BLOCK, OFFICE_EMBEDDED_DOC_INLINE, OFFICE_EMBEDDED_SHEET_DRAWING]) {
    const anchor = readOfficeEmbeddedAnchor(metadata[key])
    if (!anchor) continue
    for (const field of ['snapshot', 'originalSnapshot'] as const) {
      const snapshot = anchor[field]
      if (!snapshot) continue
      const prepared = await prepareOfficeOleModel(officeEmbeddedSnapshotModel(snapshot), 'json', io, undefined, signal)
      assertCurrent()
      writeOfficeEmbeddedSnapshotModel(snapshot, prepared)
    }
    metadata[key] = anchor
  }
}
export function sheetClipboardOleNeedsPreparation(snapshot: SheetClipboardSnapshot): boolean {
  return snapshot.embeddings?.some(entry => remote({ files: entry.files }) || metadataNeedsPreparation(entry.shape.metadata ?? {})) ?? false
}
/** Only selected dependencies are read, then the detached clipboard is updated
 * once. A failed read cannot publish a half-portable clipboard or consume a cut. */
export async function prepareSheetClipboardOle(snapshot: SheetClipboardSnapshot, io: OfficeOleAttachmentIo | undefined,
  signal: AbortSignal | undefined, assertCurrent: () => void): Promise<boolean> {
  const entries = cloneModel(snapshot.embeddings ?? [])
  let files: Record<string, OfficeOleFile> = Object.create(null)
  for (const entry of entries) if (entry.files) files = mergeOfficeOleFileDirectory(files, entry.files)
  const prepared = await prepareOfficeOleResource({ version: 1, files }, 'json', io, undefined, signal)
  assertCurrent()
  for (const entry of entries) {
    if (entry.files) entry.files = Object.fromEntries(Object.keys(entry.files).map(id => [id, prepared.files[id]!]))
    await prepareMetadata(entry.shape.metadata ?? {}, io, signal, assertCurrent)
  }
  assertCurrent(); snapshot.embeddings = entries
  return true
}
function clipboardPayload(data: DocumentClipboardData): { attribute: string; json: string } | undefined {
  if (!data.html) return
  const match = data.html.match(new RegExp(`${DOCUMENT_RICH_CLIPBOARD_ATTRIBUTE}="([^"]*)"`, 'u'))
  if (!match) return
  const characters: Record<string, string> = { '&amp;': '&', '&lt;': '<', '&gt;': '>', '&quot;': '"', '&#39;': "'" }
  return { attribute: match[0], json: match[1]!.replace(/&(?:amp|lt|gt|quot|#39);/gu, entity => characters[entity]!) }
}
function replaceClipboardPayload(data: DocumentClipboardData, payload: { attribute: string }, value: Record<string, unknown>): DocumentClipboardData {
  const json = JSON.stringify(value)
  if (new TextEncoder().encode(json).byteLength > 32 * 1024 * 1024) throw new OfficeOleError('OLE_RESOURCE_LIMIT', '附件剪贴板来源超过 32 MiB 编码预算。')
  const characters: Record<string, string> = { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }
  const attribute = `${DOCUMENT_RICH_CLIPBOARD_ATTRIBUTE}="${json.replace(/[&<>"']/gu, character => characters[character]!)}"`
  return { ...data, html: data.html!.replace(payload.attribute, attribute) }
}
/** Capture only the selected live children before portable I/O starts. */
export function captureDocumentClipboardEmbeds(studio: OfficeStudio, model: DocumentModel, data: DocumentClipboardData):
  { data: DocumentClipboardData; assertCurrent(): void } {
  const payload = clipboardPayload(data)
  if (!payload) return { data, assertCurrent() {} }
  const value = oleRecord(JSON.parse(payload.json))
  if (!value) throw new OfficeOleError('OLE_INVALID_SOURCE', '附件剪贴板来源无效。')
  assertDocumentRichClipboardBlocks(value.blocks)
  const carriers = documentEmbeddedCarriersInBlocks(value.blocks), resource = readOfficeEmbedResource(model)
  const selected = new Set(carriers.filter(carrier => resource.embeds[carrier.anchor.embeddingId]).map(carrier => carrier.anchor.embeddingId))
  if (!selected.size) return { data, assertCurrent() {} }
  const capture = captureOfficeEmbedSnapshot(studio, model, 'copy', selected)
  for (const carrier of carriers) {
    const descriptor = resource.embeds[carrier.anchor.embeddingId]
    const anchor = descriptor && officeEmbedStoredAnchor(capture.model, descriptor)
    if (anchor) carrier.metadata[carrier.key] = cloneModel(anchor)
  }
  const assertCurrent = () => {
    if (!capture.isCurrent()) throw new OfficeOleError('OLE_SOURCE_CHANGED', '复制期间嵌入文档的内容、历史或权限已更改。')
  }
  assertCurrent()
  return { data: replaceClipboardPayload(data, payload, value), assertCurrent }
}
export function documentClipboardOleNeedsPreparation(data: DocumentClipboardData): boolean {
  const payload = clipboardPayload(data)
  if (!payload) return false
  const value = oleRecord(JSON.parse(payload.json))
  if (!value) throw new OfficeOleError('OLE_INVALID_SOURCE', '附件剪贴板来源无效。')
  assertDocumentRichClipboardBlocks(value?.blocks)
  let needed = false
  visitDocumentBlocks(value.blocks, block => {
    needed ||= remote(block.metadata[OFFICE_OLE_CLIPBOARD_FILES]) || metadataNeedsPreparation(block.metadata)
    for (const run of block.runs) needed ||= metadataNeedsPreparation(run.metadata ?? {})
  })
  return needed
}
export async function prepareDocumentClipboardOle(data: DocumentClipboardData, io: OfficeOleAttachmentIo | undefined,
  signal: AbortSignal | undefined, assertCurrent: () => void): Promise<DocumentClipboardData> {
  const payload = clipboardPayload(data)
  if (!payload) return data
  const value = oleRecord(JSON.parse(payload.json))
  if (!value) throw new OfficeOleError('OLE_INVALID_SOURCE', '附件剪贴板来源无效。')
  assertDocumentRichClipboardBlocks(value.blocks)
  const pending: Array<Record<string, unknown>> = []
  let files: Record<string, OfficeOleFile> = Object.create(null)
  visitDocumentBlocks(value.blocks, block => {
    const directory = oleRecord(block.metadata[OFFICE_OLE_CLIPBOARD_FILES])
    if (directory) { files = mergeOfficeOleFileDirectory(files, directory.files); pending.push(directory) }
  })
  const prepared = await prepareOfficeOleResource({ version: 1, files }, 'json', io, undefined, signal)
  assertCurrent()
  for (const directory of pending) directory.files = Object.fromEntries(Object.keys(oleRecord(directory.files) ?? {}).map(id => [id, prepared.files[id]!]))
  const visit = async (blocks: DocumentBlock[], depth = 0): Promise<void> => {
    if (depth > 64) throw new OfficeOleError('OLE_MODEL_CYCLE', '附件剪贴板结构超过嵌套预算。')
    for (const block of blocks) {
      await prepareMetadata(block.metadata, io, signal, assertCurrent)
      for (const run of block.runs) if (run.metadata) await prepareMetadata(run.metadata, io, signal, assertCurrent)
      for (const children of documentBlockChildContainers(block)) await visit(children, depth + 1)
    }
  }
  await visit(value.blocks); assertCurrent()
  return replaceClipboardPayload(data, payload, value)
}
