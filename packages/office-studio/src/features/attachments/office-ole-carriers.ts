import type { DocumentBlock, InlineRun } from '../../domain/model'
import type { SheetDrawingShapeDTO } from '../../domain/sheet-drawings'
import { OFFICE_NATIVE_EMBED_SOURCE_KEY, oleRecord, readOfficeOleOccurrence,
  type OfficeOleOccurrence } from '../../domain/office-ole-attachment'
import { documentEditingBlockHost, documentStoredBlockHosts, type DocumentAuxiliaryBlockHost } from '../document/model/document-block-host'
import { visitDocumentBlocks } from '../document/model/document-structural-blocks'
import { documentImageAtom } from '../document/images/document-image-atom'
import type { OfficeOleHostModel } from './office-ole-resource'

export type OfficeOleCarrier = { id: string; metadata: Record<string, unknown>; occurrence: OfficeOleOccurrence;
  nativeSource?: Record<string, unknown> } & (
  { kind: 'sheet'; sheetId: string; shape: SheetDrawingShapeDTO }
  | { kind: 'document'; block: DocumentBlock; run: InlineRun; imageId?: string; offset: number; host?: DocumentAuxiliaryBlockHost })
export interface OfficeOleTarget { unitId: string; carrierId: string }
/** Raw dependency packages also belong to editable embeds and unprojected
 * native objects, which do not have an ordinary OLE occurrence. */
export function officeOleNativeMetadata(model: OfficeOleHostModel): Record<string, unknown>[] {
  const result: Record<string, unknown>[] = []
  const add = (metadata?: Record<string, unknown>) => {
    if (metadata && oleRecord(metadata[OFFICE_NATIVE_EMBED_SOURCE_KEY])?.version === 1) result.push(metadata)
  }
  if (model.kind === 'workbook') {
    for (const sheet of model.sheets) for (const shape of sheet.shapes ?? []) add(shape.metadata)
  } else {
    const scopedHost = documentEditingBlockHost(model)
    const entries = [{ blocks: model.blocks }, ...(!scopedHost ? documentStoredBlockHosts(model) : [])]
    for (const entry of entries) visitDocumentBlocks(entry.blocks, block => {
      for (const run of block.runs) add(run.metadata)
    })
  }
  return result
}
export function officeOleCarriers(model: OfficeOleHostModel): OfficeOleCarrier[] {
  const result: OfficeOleCarrier[] = []
  if (model.kind === 'workbook') {
    for (const sheet of model.sheets) for (const shape of sheet.shapes ?? []) {
      const occurrence = readOfficeOleOccurrence(shape.metadata)
      if (occurrence && shape.metadata) result.push({ id: shape.id, kind: 'sheet', sheetId: sheet.id, shape, metadata: shape.metadata,
        occurrence, nativeSource: oleRecord(shape.metadata[OFFICE_NATIVE_EMBED_SOURCE_KEY]) })
    }
  } else {
    const scopedHost = documentEditingBlockHost(model)
    const entries = [{ blocks: model.blocks, host: scopedHost }, ...(!scopedHost ? documentStoredBlockHosts(model) : [])]
    for (const entry of entries) visitDocumentBlocks(entry.blocks, block => {
      let offset = 0
      for (const run of block.runs) {
        const occurrence = run.text === '\uFFFC' && readOfficeOleOccurrence(run.metadata)
        if (occurrence && run.metadata) result.push({ id: run.id, kind: 'document', block, run, metadata: run.metadata,
          occurrence, imageId: documentImageAtom(run)?.imageId, offset,
          ...(entry.host ? { host: entry.host } : {}), nativeSource: oleRecord(run.metadata[OFFICE_NATIVE_EMBED_SOURCE_KEY]) })
        offset += run.text.length
      }
    })
  }
  if (new Set(result.map(carrier => carrier.id)).size !== result.length) throw new TypeError('附件对象标识被多个宿主共享。')
  return result
}
export function officeOleCarrier(model: OfficeOleHostModel, id: string): OfficeOleCarrier | undefined {
  return officeOleCarriers(model).find(carrier => carrier.id === id)
}
