import type { SheetSmartArtData } from '../../domain/sheet-shapes.ts'
import { assertSheetShapeJson, SheetShapeError } from './sheet-shape-model.ts'
import { sheetShapeDataFromPublic, sheetShapeGeometryFromPublic, sheetShapeTextFromPublic, sheetSmartArtFromPublic, sheetSmartArtNodeFromPublic, type SheetShapePublicInputOptions } from './sheet-shape-public-input.ts'
import type { SheetSmartArtOperation } from './sheet-smart-art.ts'
import { sheetImageResourceFromDataUrl } from '../sheet-images/sheet-image-source.ts'

const record = (value: unknown): Record<string, unknown> => { if (!value || typeof value !== 'object' || Array.isArray(value)) throw new SheetShapeError('SHEET_SHAPE_SMARTART_OPERATION', 'SmartArt操作必须是对象。'); return value as Record<string, unknown> }
const requiredString = (value: unknown): string => { if (typeof value !== 'string' || !value.trim()) throw new SheetShapeError('SHEET_SHAPE_SMARTART_OPERATION', 'SmartArt操作标识无效。'); return value }
export function sheetSmartArtPresentationUpdateFromPublic(value: unknown, options: SheetShapePublicInputOptions = {}): Extract<SheetSmartArtOperation,{kind:'presentation'}>['update'] {
  const update = record(value), data = update.shapeData ? record(update.shapeData) : undefined, source = data && (data.shapeType !== undefined || data.customGeometry !== undefined || data.adjustValues !== undefined) ? { ...(data.customGeometry ? {preset:'none'} : typeof data.shapeType === 'string' ? {preset:data.shapeType} : {}), ...(data.customGeometry ? { geometry: sheetShapeGeometryFromPublic(data.customGeometry) } : {}), ...(data.adjustValues ? { adjustments: record(data.adjustValues) as Record<string,number> } : {}) } : undefined
  return { ...(data ? { data: sheetShapeDataFromPublic(data,options) } : {}), ...(source ? {source} : {}), ...(update.transform ? {geometry:JSON.parse(JSON.stringify(update.transform))} : {}) }
}
/** v1.6.0's complete public operation discriminant maps into one local command
 * model. Canonical operations and public operations never run separate engines. */
export function sheetSmartArtOperationFromPublic(value: unknown, options: SheetShapePublicInputOptions = {}): SheetSmartArtOperation {
  assertSheetShapeJson(value); const source = record(value), type = source.type
  if (source.kind !== undefined) return JSON.parse(JSON.stringify(source)) as SheetSmartArtOperation
  const nodeId = () => requiredString(source.nodeId), id = () => requiredString(source.presentationShapeId), position = () => { const value = requiredString(source.position); if (!['before', 'after', 'above', 'below', 'assistant'].includes(value)) throw new SheetShapeError('SHEET_SHAPE_SMARTART_OPERATION', 'SmartArt插入位置无效。'); return value as 'before' | 'after' | 'above' | 'below' | 'assistant' }
  if (type === 'replace') { const data = record(source.data); return { kind: 'replace', data: Object.hasOwn(data, 'presentationOrder') ? data as unknown as SheetSmartArtData : sheetSmartArtFromPublic(data, options) } }
  if (type === 'insertNode') return { kind: 'insert', input: { node: source.node ? sheetSmartArtNodeFromPublic(source.node, options) : { id: nodeId(), role: position() === 'assistant' ? 'assistant' : 'node', childIds: [], text: { text: '' } }, position: position(), ...(source.targetNodeId ? { targetNodeId: requiredString(source.targetNodeId) } : {}) } }
  if (type === 'deleteNode' || type === 'promoteNode' || type === 'demoteNode') return { kind: type === 'deleteNode' ? 'delete' : type === 'promoteNode' ? 'promote' : 'demote', nodeId: nodeId() }
  if (type === 'moveNode') { const where = position(); if (where === 'assistant') throw new SheetShapeError('SHEET_SHAPE_SMARTART_OPERATION', '移动节点不能使用assistant位置。'); return { kind: 'move', input: { nodeId: nodeId(), targetNodeId: requiredString(source.targetNodeId), position: where } } }
  if (type === 'updateNode') {
    const update = record(source.update), role = update.role === 'content' ? 'node' : update.role, fontSizeMode = update.fontSizeMode === 'auto' ? 'automatic' : update.fontSizeMode
    if (role !== undefined && role !== 'node' && role !== 'assistant' || fontSizeMode !== undefined && fontSizeMode !== 'automatic' && fontSizeMode !== 'manual') throw new SheetShapeError('SHEET_SHAPE_SMARTART_OPERATION', 'SmartArt节点角色或字号模式无效。')
    return { kind: 'node', nodeId: nodeId(), update: { ...(role === undefined ? {} : { role }), ...(fontSizeMode === undefined ? {} : { fontSizeMode }), ...(update.text === undefined ? {} : { text: sheetShapeTextFromPublic(update.text, options) }) } }
  }
  if (type === 'updateNodeText') { if (typeof source.text !== 'string') throw new SheetShapeError('SHEET_SHAPE_SMARTART_OPERATION', 'SmartArt文字必须是字符串。'); return { kind: 'nodeText', nodeId: nodeId(), text: source.text } }
  if (type === 'updatePresentationShape') return { kind: 'presentation', id: id(), update: sheetSmartArtPresentationUpdateFromPublic(source.update,options) }
  if (type === 'updatePresentationText') return { kind: 'presentationText', id: id(), text: sheetShapeTextFromPublic(source.shapeText, options), ...(source.fontSizeChanged === undefined ? {} : { fontSizeChanged: source.fontSizeChanged === true }), ...(source.fontSizeNodeId ? { fontSizeNodeId: requiredString(source.fontSizeNodeId) } : {}) }
  if (type === 'replacePresentationImage') return { kind: 'presentationImage', id: id(), resource: sheetImageResourceFromDataUrl(requiredString(source.source)) }
  if (type === 'setDirection') { const direction = source.direction === 'rightToLeft' ? 'rtl' : source.direction === 'leftToRight' ? 'ltr' : source.direction; if (direction !== 'ltr' && direction !== 'rtl') throw new SheetShapeError('SHEET_SHAPE_SMARTART_OPERATION', 'SmartArt方向无效。'); return { kind: 'direction', direction } }
  if (type === 'setLayout') return { kind: 'layout', id: requiredString(source.layoutId), category: typeof source.category === 'string' ? source.category : '' }
  if (type === 'setQuickStyle') return { kind: 'quickStyle', id: requiredString(source.quickStyleId) }
  if (type === 'setColorStyle') return { kind: 'colorStyle', id: requiredString(source.colorStyleId) }
  if (type === 'reset') return { kind: 'reset' }
  throw new SheetShapeError('SHEET_SHAPE_SMARTART_OPERATION', `未知SmartArt公开操作：${String(type)}。`)
}
