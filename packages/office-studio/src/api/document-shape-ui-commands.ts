import { DocInputKind } from '../domain/document-kinds'
import type { OfficeStudio } from './office-studio'
import type { Disposable } from './events'
import type { DocumentModel } from '../domain/model'
import type { DocumentSelection } from '../features/document/model/document-model'
import type { DocumentShapeCommand } from '../features/document/commands/document-shape-commands'
import { FDocument } from './facade'
import { assertDocumentShapeRequestData } from './document-shape-command-host'
import { DOCUMENT_SHAPE_UI_COMMANDS as UI, requestDocumentShapeEditor, type DocumentShapeUiRequest } from './document-shape-editors'
import { cloneModel } from '../domain/serialization'
import { documentModelForBlockHost } from '../features/document/services/document-block-host'
import { documentId, collapsedSelection, textTargets } from '../features/document/model/document-model'
import { sameDocumentInputLocation } from '../features/document/model/document-input-session'
import { sameDocumentBlockHost } from '../features/document/model/document-block-host'
import { assertDocumentShapeEditable } from '../features/document/commands/document-shape-commands'
import { documentShapePermissionTargets } from '../features/document/shapes/document-shape-permissions'
import { assertDocumentPermission } from '../features/document/permissions/document-permissions'
import { SHEET_SHAPE_CATALOG, sheetShapeDefaultData } from '../features/sheet-shapes/sheet-shape-catalog'
import { applySheetShapeQuickStyle } from '../features/sheet-shapes/sheet-shape-quick-styles'
import { patchSheetShapeText } from '../features/sheet-shapes/sheet-shape-text-edit'
import type { SheetShapeText } from '../domain/sheet-shapes'
import type { SheetShapeCreateInput } from '../features/sheet-shapes/sheet-shape-authoring'

export type DocumentShapeUiInput = { unitId?: string; shapeId?: string; expectedRevision?: number; expectedHistoryGeneration?: number; value?: string; close?: boolean;
  create?: SheetShapeCreateInput; presetId?: string; textPatch?: Partial<SheetShapeText> }
export function planDocumentShapeUiMutation(model: DocumentModel,selection: DocumentSelection,id:string,raw:unknown,userId:string):DocumentShapeCommand|null {
  assertDocumentShapeRequestData(raw??{})
  const input=JSON.parse(JSON.stringify(raw??{})) as DocumentShapeUiInput
  if(id===UI.insert&&input.create){const create=input.create,entry=create.catalogId?SHEET_SHAPE_CATALOG.flatMap(group=>group.entries).find(entry=>entry.id===create.catalogId):undefined
    if(create.catalogId&&!entry)throw new RangeError('形状目录项不存在。')
    const point=selection.focus
    return {id:'doc.command.insert-shape',shapeId:documentId('shape'),shapeType:entry?.preset??create.preset??'rect',shapeData:create.shapeData??(entry?sheetShapeDefaultData(entry):undefined),
      ...(create.source?{source:create.source}:{}),...(create.name!==undefined?{name:create.name}:{}),...(create.description!==undefined?{description:create.description}:{}),
      ...(create.visible!==undefined?{visible:create.visible}:{}),...(create.selectable!==undefined?{selectable:create.selectable}:{}),
      transform:{width:create.width??160,height:create.height??100,rotation:create.rotation??0},placement:{wrappingStyle:'inline',anchor:{paragraphId:point.cellBlockId??point.blockId,position:'offset',offset:point.offset}}}}
  if(![UI.quick,UI.changeType,UI.textPatch].some(value=>value===id))return null
  const shape=model.shapes?.find(shape=>shape.id===input.shapeId)
  if(!shape)throw new RangeError('请先选择一个形状。')
  if(id===UI.quick){if(typeof input.presetId!=='string')throw new TypeError('形状快速样式无效。');return {id:'doc.command.update-shape-data',shapeId:shape.id,patch:{shapeData:applySheetShapeQuickStyle(shape.shapeData,input.presetId,shape.shapeData?.connector?'line':'shape')}}}
  if(id===UI.changeType){const entry=SHEET_SHAPE_CATALOG.flatMap(group=>group.entries).find(entry=>entry.id===input.create?.catalogId)
    if(!entry||entry.group==='line'||shape.shapeData?.connector)throw new RangeError('连接器不能通过普通形状目录更改类型。')
    return {id:'doc.command.update-shape-data',shapeId:shape.id,shapeType:entry.preset}}
  if(!input.textPatch)throw new TypeError('形状文字属性为空。')
  return {id:'doc.command.update-shape-data',shapeId:shape.id,patch:{shapeData:{...shape.shapeData,version:1,text:patchSheetShapeText(shape.shapeData?.text??{text:''},input.textPatch,userId)}}}
}
export function resolveDocumentShapeUiTarget(api: OfficeStudio, raw: unknown): { input: DocumentShapeUiInput; document: FDocument; target: DocumentShapeUiRequest; current(): boolean } {
  assertDocumentShapeRequestData(raw ?? {})
  if (raw !== undefined && (!raw || typeof raw !== 'object' || Array.isArray(raw))) throw new TypeError('文档形状界面参数必须为普通对象。')
  const input: DocumentShapeUiInput = JSON.parse(JSON.stringify(raw ?? {}))
  for(const key of ['unitId','shapeId'] as const)if(input[key]!==undefined&&(typeof input[key]!=='string'||!input[key]!.trim()))throw new TypeError('形状界面标识无效。')
  for(const key of ['expectedRevision','expectedHistoryGeneration'] as const)if(input[key]!==undefined&&(!Number.isSafeInteger(input[key])||input[key]!<0))throw new TypeError('形状界面版本无效。')
  const id = input.unitId ?? api.activeDocumentId, source = api.getDocumentModel(id)
  if (!source || api.isDisposed || api.editor.state.activeKind !== 'document' || api.activeDocumentId !== id) throw new RangeError('文档形状界面目标不是当前文档。')
  const document = new FDocument(api,id), revision = document.getModelRevision(), historyGeneration = document.getHistoryGeneration(), session = document.getInputState(), userId = api.currentUserId
  if (input.expectedRevision !== undefined && input.expectedRevision !== revision || input.expectedHistoryGeneration !== undefined && input.expectedHistoryGeneration !== historyGeneration) throw new RangeError('文档形状界面版本已变化。')
  const shape = input.shapeId === undefined ? undefined : source.shapes?.find(shape => shape.id === input.shapeId)
  if (input.shapeId !== undefined && !shape) throw new RangeError('文档形状界面目标已删除。')
  const host = shape ? shape.placement.host : session?.valid && session.location.kind === DocInputKind.Body ? session.location.host : undefined
  const scoped = host ? documentModelForBlockHost(source,host) : source, first = textTargets(scoped)[0]
  if (!first) throw new RangeError('文档形状界面没有真实文字宿主。')
  const selection = session?.valid && session.location.kind === DocInputKind.Body && sameDocumentBlockHost(session.location.host,host)
    ? cloneModel(session.location.selection) : collapsedSelection({...first,offset:0})
  const target: DocumentShapeUiRequest = {kind:'format',unitId:id,source,revision,historyGeneration,selection,
    ...(host?{host:cloneModel(host)}:{}),...(shape?{shapeId:shape.id}:{}),...(session?{inputSession:cloneModel(session)}:{})}
  const current = () => !api.isDisposed && api.currentUserId===userId && api.editor.state.activeKind==='document' && api.activeDocumentId===id
    && api.getDocumentModel(id)===source && document.getModelRevision()===revision && document.getHistoryGeneration()===historyGeneration
    && (()=>{const latest=document.getInputState();return !session&&!latest||!!session&&!!latest&&session.valid===latest.valid&&session.generation===latest.generation&&sameDocumentInputLocation(session.location,latest.location)})()
  const permission = {documentId:id,userId}, targets = shape ? documentShapePermissionTargets(source,shape.id) : []
  assertDocumentPermission(source.permissionRules??[],permission,'view',targets)
  return {input,document,target,current}
}
/** UI and facade helpers share the domain transaction. Opening panels and
 * toggling toolbars never creates document content or a second history. */
export function registerDocumentShapeUiCommands(api: OfficeStudio): Disposable {
  const owners = Object.values(UI).map(id => api.registerCommand<unknown,boolean>(id,raw => {
    const {input,document,target,current}=resolveDocumentShapeUiTarget(api,raw)
    if (!current()) return false
    const shape=target.shapeId?target.source.shapes?.find(shape=>shape.id===target.shapeId):undefined
    const scoped=target.host?documentModelForBlockHost(target.source,target.host):target.source
    const edit=()=>{if(!shape)throw new RangeError('请先选择一个形状。');assertDocumentShapeEditable(scoped,shape.id,{documentId:target.unitId,userId:api.currentUserId});if(!current())throw new RangeError('形状输入位置已变化。');return shape}
    const execute=(command: Parameters<FDocument['executeCommand']>[0])=>current()&&document.executeCommand({...command,...(target.host?{host:target.host}:{})},target.selection).changed
    const mutation=planDocumentShapeUiMutation(scoped,target.selection,id,input,api.currentUserId)
    if(mutation){if(mutation.id!=='doc.command.insert-shape')edit();return execute(mutation)}
    const kind:DocumentShapeUiRequest['kind']=id===UI.insert?'picker':id===UI.objects?'objects':id===UI.text?'text':id===UI.floating?'toggle-toolbar':id===UI.smartArt?'smart-art':'format'
    const close = id === UI.closeFormat || input.close === true || input.value === 'close'
    if (kind !== 'picker' && kind !== 'objects' && !(kind === 'format' && close && !shape)) edit()
    return current() && requestDocumentShapeEditor(api, { ...target, kind, ...(close ? { close: true } : {}) })
  }))
  return {dispose(){for(const owner of owners)owner.dispose()}}
}
