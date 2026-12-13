import type { OfficeStudio } from '../../api/office-studio'
import { cloneCommandPayload } from '../../platform/commands/command-payload'
import { OFFICE_OLE_DRAWING, OfficeOleError, normalizeOfficeOleOnlineUnit, oleRecord, officeOleNameParts, officeOleRename,
  type OfficeOleFile, type OfficeOleOnlineUnit } from '../../domain/office-ole-attachment'
import { officeOleCarrier, type OfficeOleCarrier, type OfficeOleTarget } from './office-ole-carriers'
import { readOfficeOleResource, writeOfficeOleResource, type OfficeOleHostModel } from './office-ole-resource'
import { documentImageAtom, setDocumentImageAtom } from '../document/images/document-image-atom'
import { officeOleDisplayMatches, officeOleUsesFile, officeOleEditablePart, replaceOfficeOleEditablePart, replaceOfficeOlePresentation,
  type OfficeOleEditablePart } from './office-ole-native'
import { assertDocumentPermission, permissionTargetsForBlock, permissionTargetsForImage } from '../document/permissions/document-permissions'
import { assertDocumentImageEditable } from '../document/commands/document-image-commands'
import { sheetDrawingRefAffectedRanges, removeSheetDrawings } from '../sheet-drawings/sheet-drawing-host'
import { hydrateOfficeImageResource } from '../sheet-images/sheet-image-native-resource'
import { executeDocumentCommand } from '../document/commands/document-commands'
import { officeOleFor } from './office-ole-runtime'

export const OFFICE_OLE_COMMANDS = Object.freeze({ rename: 'ole.command.rename', remove: 'ole.command.remove',
  setOnlineUnit: 'ole.command.set-online-unit', preview: 'ole.operation.preview', download: 'ole.operation.download',
  convert: 'ole.operation.convert-to-online', open: 'ole.operation.open-online', editWorkbook: 'ole.operation.edit-workbook',
  saveWorkbook: 'ole.operation.save-workbook', editDocument: 'ole.operation.edit-document', saveDocument: 'ole.operation.save-document' } as const)
export function officeOleHost(studio: OfficeStudio, unitId: string): OfficeOleHostModel {
  const model = studio.getWorkbookModel(unitId) ?? studio.getDocumentModel(unitId)
  if (!model || studio.isDisposed) throw new OfficeOleError('OLE_HOST_CLOSED', '附件来源文档已关闭。')
  return model
}
export function requireOfficeOleCarrier(studio: OfficeStudio, target: OfficeOleTarget): { model: OfficeOleHostModel; carrier: OfficeOleCarrier } {
  const model = officeOleHost(studio, target.unitId), carrier = officeOleCarrier(model, target.carrierId)
  if (!carrier) throw new OfficeOleError('OLE_OBJECT_REMOVED', '附件对象已删除。')
  return { model, carrier }
}
export function assertOfficeOleAccess(studio: OfficeStudio, target: OfficeOleTarget, action: 'view' | 'edit' | 'copy' | 'export' | 'print'): void {
  const { model, carrier } = requireOfficeOleCarrier(studio, target)
  studio.assertContentReadAllowed(target.unitId)
  if (action === 'edit' && studio.isReadOnly) throw new OfficeOleError('OLE_READONLY', '只读文档不能修改附件。')
  if (action === 'copy') studio.assertCanCopyContent(target.unitId)
  if (model.kind === 'workbook' && carrier.kind === 'sheet') {
    studio.assertCanViewWorksheet(target.unitId, carrier.sheetId)
    const ranges = sheetDrawingRefAffectedRanges(model, carrier.sheetId, [{ kind: 'shape', id: carrier.id }])
    for (const range of ranges) {
      studio.assertCanViewRange(target.unitId, carrier.sheetId, range)
      if (action === 'edit') studio.assertCanEditRange(target.unitId, carrier.sheetId, range)
    }
    if (action === 'edit') studio.assertCanEditWorksheet(target.unitId, carrier.sheetId)
    if (action === 'export') studio.assertCanExportWorkbook(target.unitId, ranges.map(range => ({ sheetId: carrier.sheetId, range })))
    if (action === 'print') studio.assertCanPrintWorkbook(target.unitId, ranges.map(range => ({ sheetId: carrier.sheetId, range })))
  } else if (model.kind === 'document' && carrier.kind === 'document') {
    const targets = carrier.imageId ? permissionTargetsForImage(model, carrier.imageId) : permissionTargetsForBlock(model, carrier.block.id)
    const context = { documentId: target.unitId, userId: studio.currentUserId, permissionAdminUserId: studio.permissionAdminUserId, readOnly: studio.isReadOnly }
    assertDocumentPermission(model.permissionRules ?? [], context, 'view', targets)
    if (action !== 'view') assertDocumentPermission(model.permissionRules ?? [], context, action === 'print' ? 'export' : action, targets)
    if (action === 'edit' && carrier.imageId) assertDocumentImageEditable(model, carrier.imageId)
    if (action === 'export') studio.assertCanExportDocument(target.unitId)
    if (action === 'print') studio.assertCanPrintDocument(target.unitId)
  }
}
function commit(studio: OfficeStudio, target: OfficeOleTarget, label: string, update: (model: OfficeOleHostModel, carrier: OfficeOleCarrier) => void): boolean {
  assertOfficeOleAccess(studio, target, 'edit')
  const { model } = requireOfficeOleCarrier(studio, target)
  const change = (candidate: OfficeOleHostModel) => {
    const carrier = officeOleCarrier(candidate, target.carrierId)
    if (!carrier) throw new OfficeOleError('OLE_OBJECT_REMOVED', '附件对象已删除。')
    update(candidate, carrier)
  }
  return model.kind === 'workbook' ? studio.commitWorkbook(target.unitId, label, change, false) : studio.commitDocument(target.unitId, label, change)
}
export function commitOfficeOleEditable(studio: OfficeStudio, target: OfficeOleTarget, attachmentId: string,
  part: OfficeOleEditablePart, replacement: OfficeOleFile, previews: OfficeOleFile | readonly OfficeOleFile[] = [],
  projection?: OfficeOleFile): boolean {
  return commit(studio, target, part.kind === 'workbook' ? '保存嵌入工作簿' : '保存嵌入文档', (model, carrier) => {
    const resource = readOfficeOleResource(model), original = resource.files[attachmentId]
    const current = original && officeOleEditablePart(carrier, original)
    if (carrier.occurrence.attachmentId !== attachmentId || !current || current.kind !== part.kind || current.path !== part.path
      || original?.mimeType !== replacement.mimeType || current.rawFileId !== part.rawFileId
      || current.wrapped !== part.wrapped || current.relationshipId !== part.relationshipId)
      throw new OfficeOleError('OLE_SOURCE_CHANGED', '附件的原生来源已更换。')
    resource.files[replacement.sha256] = replacement
    replaceOfficeOleEditablePart(carrier, current, attachmentId, replacement.sha256)
    const obsolete = new Set<string>()
    for (const preview of Array.isArray(previews) ? previews : [previews]) {
      const replaced = replaceOfficeOlePresentation(carrier, preview)
      const metafile = /^image\/(?:x-)?[ew]mf$/u.test(preview.mimeType)
      const display = metafile ? projection : preview
      if (display?.dataBase64 && replaced.length) {
        const src = `data:${display.mimeType};base64,${display.dataBase64}`
        const refresh = (current: string) => {
          if (!officeOleDisplayMatches(carrier, current, replaced, resource.files)) return false
          if (carrier.nativeSource) {
            if (metafile) carrier.nativeSource.previewProjection = { original: preview.sha256, display: display.sha256 }
            else delete carrier.nativeSource.previewProjection
          }
          return true
        }
        if (carrier.kind === 'sheet') {
          const fill = carrier.shape.shapeData?.fill
          const picture = fill?.kind === 'picture' ? fill.picture : undefined
          const native = oleRecord(carrier.metadata.nativePresentationImage)
          const bound = oleRecord(native?.resource)
          if (picture && (picture.resource.id.startsWith('ole-preview-')
            || bound && bound.id === picture.resource.id && bound.source === picture.resource.source) && refresh(picture.resource.source)) {
            picture.resource = hydrateOfficeImageResource({ ...picture.resource, source: src })
            if (native && bound && bound.id === picture.resource.id) native.resource = { ...picture.resource }
          }
        } else {
          const atom = documentImageAtom(carrier.run)
          if (atom && refresh(atom.image.src)) setDocumentImageAtom(carrier.run, atom.imageId, { ...atom.image, src })
        }
      }
      if (replaced.length) resource.files[preview.sha256] = preview
      for (const id of replaced) obsolete.add(id)
    }
    for (const id of [attachmentId, ...obsolete]) if (!officeOleUsesFile(model, id)) delete resource.files[id]
    writeOfficeOleResource(model, resource)
  })
}
export function registerOfficeOleCommands(studio: OfficeStudio): void {
  studio.registerCommand<OfficeOleTarget & { baseName: string }, boolean>(OFFICE_OLE_COMMANDS.rename, raw => {
    const input = cloneCommandPayload(raw), { model, carrier } = requireOfficeOleCarrier(studio, input)
    const file = carrier.occurrence.attachmentId && readOfficeOleResource(model).files[carrier.occurrence.attachmentId]
    const extension = officeOleNameParts(carrier.occurrence.fileName ?? (file ? file.name : '')).extension
    const name = officeOleRename(input.baseName, extension)
    return commit(studio, input, '重命名附件', (_, current) => { current.metadata[OFFICE_OLE_DRAWING] = { ...current.occurrence, fileName: name } })
  })
  studio.registerCommand<OfficeOleTarget & { onlineUnit: OfficeOleOnlineUnit; attachmentId: string }, boolean>(OFFICE_OLE_COMMANDS.setOnlineUnit, raw => {
    const input = cloneCommandPayload(raw), onlineUnit = normalizeOfficeOleOnlineUnit(input.onlineUnit)
    if (onlineUnit.unitId === input.unitId) throw new OfficeOleError('OLE_INVALID_UNIT', '在线转换必须创建独立文档。')
    return commit(studio, input, '保存附件在线文档引用', (_, carrier) => {
      if (carrier.occurrence.attachmentId !== input.attachmentId) throw new OfficeOleError('OLE_SOURCE_CHANGED', '转换来源附件已更换。')
      carrier.metadata[OFFICE_OLE_DRAWING] = { ...carrier.occurrence, onlineUnit }
    })
  })
  studio.registerCommand<OfficeOleTarget, boolean>(OFFICE_OLE_COMMANDS.remove, raw => {
    const input = cloneCommandPayload(raw)
    return commit(studio, input, '删除附件', (model, carrier) => {
      if (model.kind === 'workbook' && carrier.kind === 'sheet') removeSheetDrawings(model, carrier.sheetId, [{ kind: 'shape', id: carrier.id }])
      else if (model.kind === 'document' && carrier.kind === 'document') {
        const point = { blockId: carrier.block.id, offset: carrier.offset }
        if (!carrier.imageId) throw new OfficeOleError('OLE_INVALID_DRAWING', '附件缺少实际图片原子。')
        executeDocumentCommand(model, { anchor: point, focus: point }, { id: 'doc.command.remove-image', imageId: carrier.imageId,
          ...(carrier.host ? { host: carrier.host } : {}) }, { documentId: input.unitId, userId: studio.currentUserId, permissionAdminUserId: studio.permissionAdminUserId })
      }
      // The host history and other occurrences continue owning the original files.
    })
  })
  studio.registerCommand(OFFICE_OLE_COMMANDS.preview, (input: OfficeOleTarget) => officeOleFor(studio).preview(input), { asynchronous: true })
  studio.registerCommand(OFFICE_OLE_COMMANDS.download, (input: OfficeOleTarget) => officeOleFor(studio).download(input), { asynchronous: true })
  studio.registerCommand(OFFICE_OLE_COMMANDS.convert, (input: OfficeOleTarget) => officeOleFor(studio).convert(input), { asynchronous: true })
  studio.registerCommand(OFFICE_OLE_COMMANDS.open, (input: OfficeOleTarget) => officeOleFor(studio).open(input))
  studio.registerCommand(OFFICE_OLE_COMMANDS.editWorkbook, (input: OfficeOleTarget) => officeOleFor(studio).editWorkbook(input), { asynchronous: true })
  studio.registerCommand(OFFICE_OLE_COMMANDS.saveWorkbook, (input: OfficeOleTarget) => officeOleFor(studio).saveWorkbook(input), { asynchronous: true })
  studio.registerCommand(OFFICE_OLE_COMMANDS.editDocument, (input: OfficeOleTarget) => officeOleFor(studio).editDocument(input), { asynchronous: true })
  studio.registerCommand(OFFICE_OLE_COMMANDS.saveDocument, (input: OfficeOleTarget) => officeOleFor(studio).saveDocument(input), { asynchronous: true })
}
