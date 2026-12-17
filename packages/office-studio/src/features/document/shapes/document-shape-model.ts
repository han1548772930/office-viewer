import { DocHostKind, DocWrapStyle, isDocumentNoteKind } from '../../../domain/document-kinds'
import type { DocumentModel } from '../../../domain/model'
import type { DocumentDrawingHost, DocumentDrawingPosition, DocumentDrawingShapeDTO, DocumentShapePlacement } from '../../../domain/document-shapes'
import { assertSheetShapeJson, normalizeShapeRenderInput, SHEET_SHAPE_MAX_OBJECTS } from '../../sheet-shapes/sheet-shape-model'
import { SHEET_SHAPE_PRESET_GEOMETRY } from '../../sheet-shapes/sheet-shape-geometry'
import { documentShapePlaceholderIndex, assertDocumentShapePlaceholderOwners } from './document-shape-anchors'
import { sameDocumentBlockHost } from '../model/document-block-host'
import { sheetShapeGeometry } from '../../sheet-shapes/sheet-shape-geometry'

export class DocumentShapeError extends Error {
  readonly code: string;
  constructor(code: string, message: string) { super(`${code}: ${message}`);
    this.code = code;
     this.name = 'DocumentShapeError' }
}
export { normalizeDocumentDrawingState } from './document-drawing-state'
function invalid(message: string): never { throw new DocumentShapeError('DOCUMENT_SHAPE_INVALID', message) }
function object(value: unknown, allowed?: readonly string[]): asserts value is Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value) || allowed && Object.keys(value).some(key => !allowed.includes(key))) invalid('文档形状字段或结构无效。')
}
function identity(value: unknown): asserts value is string {
  if (typeof value !== 'string' || !value.trim() || value.length > 4096 || /[\r\n\u0000]/.test(value)) invalid('文档形状标识无效。')
}
function finite(value: unknown, min = -1e9, max = 1e9): asserts value is number {
  if (typeof value !== 'number' || !Number.isFinite(value) || value < min || value > max) invalid('文档形状尺寸或位置超出允许范围。')
}
export function normalizeDocumentDrawingHost(value: unknown): DocumentDrawingHost {
  assertSheetShapeJson(value)
  object(value)
  if (value.kind === DocHostKind.Story) {
    object(value, ['kind','sectionId','story']); identity(value.sectionId)
    if (!['header','footer','firstPageHeader','firstPageFooter','evenPageHeader','evenPageFooter'].includes(String(value.story))) invalid('文档形状页眉页脚类型无效。')
  } else if (value.kind === DocHostKind.Note) {
    object(value, ['kind','noteKind','noteId']); identity(value.noteId)
    if (!isDocumentNoteKind(value.noteKind)) invalid('文档形状注释类型无效。')
  } else if (value.kind === DocHostKind.NoteDecoration) {
    object(value, ['kind','noteKind','decoration','dormantIndex'])
    if (!isDocumentNoteKind(value.noteKind)
      || !['separator','continuationSeparator','continuationNotice'].includes(String(value.decoration))) invalid('文档形状分隔内容区无效。')
    if (value.dormantIndex !== undefined && (!Number.isSafeInteger(value.dormantIndex) || Number(value.dormantIndex) < 0)) invalid('文档形状休眠内容区索引无效。')
  } else invalid('文档形状内容区不存在。')
  return JSON.parse(JSON.stringify(value)) as DocumentDrawingHost
}
function position(value: unknown, vertical: boolean): DocumentDrawingPosition {
  object(value, ['relativeFrom','posOffset','align','percent'])
  if (!Number.isInteger(value.relativeFrom) || Number(value.relativeFrom) < 0 || Number(value.relativeFrom) > 7) invalid('文档形状定位基准无效。')
  if (value.posOffset !== undefined) finite(value.posOffset, -100000, 100000)
  if (value.percent !== undefined) finite(value.percent, -1000, 1000)
  if (value.align !== undefined && (!Number.isInteger(value.align) || Number(value.align) < 0 || Number(value.align) > (vertical ? 4 : 6))) invalid('文档形状定位对齐无效。')
  if (['posOffset','align','percent'].filter(key => value[key] !== undefined).length > 1) invalid('文档形状只能采用一种定位值。')
  return JSON.parse(JSON.stringify(value)) as DocumentDrawingPosition
}
export function normalizeDocumentShapePlacement(value: unknown): DocumentShapePlacement {
  assertSheetShapeJson(value)
  object(value, ['host','anchor','wrappingStyle','positionH','positionV','distances','wrapSide','layer','allowOverlap','layoutInCell','lockAnchor'])
  object(value.anchor, ['paragraphId','runId']); identity(value.anchor.paragraphId); identity(value.anchor.runId)
  if (!['inline','behindText','inFrontOfText','wrapSquare','wrapTopAndBottom'].includes(String(value.wrappingStyle))) invalid('文档形状环绕类型无效。')
  if (value.wrappingStyle === DocWrapStyle.Inline && (value.positionH !== undefined || value.positionV !== undefined)) invalid('行内形状不能指定浮动位置。')
  if (value.host !== undefined) normalizeDocumentDrawingHost(value.host)
  if (value.positionH !== undefined) position(value.positionH, false)
  if (value.positionV !== undefined) position(value.positionV, true)
  if (value.distances !== undefined) {
    object(value.distances, ['top','right','bottom','left'])
    for (const side of ['top','right','bottom','left']) finite(value.distances[side], 0, 100000)
  }
  if (value.wrapSide !== undefined && !['both','left','right','largest'].includes(String(value.wrapSide))) invalid('文档形状环绕侧无效。')
  if (value.layer !== undefined && (!Number.isSafeInteger(value.layer) || Math.abs(Number(value.layer)) > 1000000)) invalid('文档形状层级无效。')
  for (const key of ['allowOverlap','layoutInCell','lockAnchor']) if (value[key] !== undefined && typeof value[key] !== 'boolean') invalid('文档形状位置选项必须为布尔值。')
  return JSON.parse(JSON.stringify(value)) as DocumentShapePlacement
}
export function normalizeDocumentShape(value: unknown): DocumentDrawingShapeDTO {
  assertSheetShapeJson(value)
  object(value, ['id','name','description','visible','selectable','geometry','source','shapeData','placement','metadata'])
  identity(value.id)
  for (const key of ['name','description']) if (value[key] !== undefined && (typeof value[key] !== 'string' || String(value[key]).length > 32768)) invalid('文档形状名称或说明超出预算。')
  for (const key of ['visible','selectable']) if (value[key] !== undefined && typeof value[key] !== 'boolean') invalid('文档形状显示/选择选项无效。')
  if (value.metadata !== undefined) object(value.metadata)
  const { placement: rawPlacement, ...rawGraphics } = value
  const graphics = normalizeShapeRenderInput(rawGraphics), { source, shapeData } = graphics, placement = normalizeDocumentShapePlacement(rawPlacement)
  if (source.kind === 'preset' && source.preset !== 'none' && source.preset !== 'smartArt' && !Object.hasOwn(SHEET_SHAPE_PRESET_GEOMETRY, source.preset)) invalid('文档形状预设不存在。')
  if (source.kind === 'preset' && source.preset === 'smartArt' && !shapeData?.smartArt) invalid('文档 SmartArt 缺少真实逻辑图。')
  return { ...graphics, placement }
}
export function normalizeDocumentShapes(value: unknown, document?: DocumentModel): DocumentDrawingShapeDTO[] {
  if (value === undefined) return []
  assertSheetShapeJson(value)
  if (!Array.isArray(value) || value.length > SHEET_SHAPE_MAX_OBJECTS) invalid('文档形状集合超过数量预算。')
  const shapes = value.map(normalizeDocumentShape), byId = new Map<string, DocumentDrawingShapeDTO>()
  for (const shape of shapes) { if (byId.has(shape.id)) invalid('文档形状标识重复。'); byId.set(shape.id, shape) }
  for (const shape of shapes) for (const endpoint of [shape.shapeData?.connector?.start, shape.shapeData?.connector?.end]) {
    if (!endpoint?.shapeId) continue
    const target = byId.get(endpoint.shapeId)
    if (!target || target.id === shape.id || !sameDocumentBlockHost(target.placement.host, shape.placement.host)) invalid('文档连接线目标不存在或不属于同一内容区。')
    if (!Number.isSafeInteger(endpoint.connectionIndex) || !sheetShapeGeometry(target)?.connections[endpoint.connectionIndex!]) invalid('文档连接线目标连接点不存在。')
  }
  if (document) assertDocumentShapePlaceholderOwners(shapes, documentShapePlaceholderIndex(document))
  return shapes
}
