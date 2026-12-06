import type { DocumentModel } from '../domain/model.ts'
import type { ShapeRenderInput, SheetShapeData, SheetShapeFill, SheetShapePresetGeometry, SheetShapeText, SheetShapeTextRun, SheetSmartArtData, SheetSmartArtNode, SheetSmartArtPresentationShape } from '../domain/sheet-shapes.ts'
import { drawingAffinePoint, invertDrawingAffine } from '../domain/drawing-affine.ts'
import { sheetShapeGeometry } from '../features/sheet-shapes/sheet-shape-geometry.ts'
import { normalizeSheetShapeData, assertSheetShapeJson, SheetShapeError } from '../features/sheet-shapes/sheet-shape-model.ts'
import { sheetShapeDataToPublic, sheetShapeGeometryToPublic, sheetShapeToPublicSnapshot, sheetSmartArtToPublic, type SheetShapePublicRecord } from '../features/sheet-shapes/sheet-shape-public.ts'
import { sheetShapeDataFromPublic, sheetShapeGeometryFromPublic, sheetShapeTextFromPublic, sheetSmartArtFromPublic, sheetSmartArtNodeFromPublic } from '../features/sheet-shapes/sheet-shape-public-input.ts'
import { parseSheetShapeSvgPath } from '../features/sheet-shapes/sheet-shape-svg.ts'
import { shapeAffineTransform, shapeWithAffineTransform } from '../features/sheet-shapes/shape-affine-transform.ts'
import { shapeAdjustmentHandles, shapeWithAdjustmentValues } from '../features/sheet-shapes/shape-adjustments.ts'
import { applySheetSmartArtOperation, layoutSheetSmartArt, normalizeSheetSmartArt, type SheetSmartArtInsert, type SheetSmartArtMove, type SheetSmartArtOperation } from '../features/sheet-shapes/sheet-smart-art.ts'
import { resolveSheetShapeConnectorRoute } from '../features/sheet-shapes/sheet-shape-connectors.ts'
import { sheetImageResourceFromDataUrl } from '../features/sheet-images/sheet-image-source.ts'
import { documentToPublicSnapshot } from './document-output.ts'
import { documentFromPublicInput } from './document-input.ts'
import { createBlankDocument } from '../domain/model.ts'
import { editSheetShapeText, formatSheetShapeText, patchSheetShapeText } from '../features/sheet-shapes/sheet-shape-text-edit.ts'
import { documentRunStyleFromBody } from './document-body-style.ts'
import { sheetSmartArtOperationFromPublic, sheetSmartArtPresentationUpdateFromPublic } from '../features/sheet-shapes/sheet-smart-art-public-operation.ts'
import { prepareSheetImageUrl } from '../features/sheet-images/sheet-image-io.ts'
import { SheetSmartArtComputeService, type SmartArtComputeOptions } from '../features/sheet-shapes/sheet-smart-art-compute.ts'
import { sheetSmartArtThemeFromShape } from '../features/sheet-shapes/sheet-smart-art-theme.ts'

export interface ShapeHandlePatch {
  source?: ShapeRenderInput['source']; shapeData?: SheetShapeData; geometry?: ShapeRenderInput['geometry']
  name?: string; description?: string; visible?: boolean; selectable?: boolean; metadata?: Record<string, unknown>
  clear?: Array<'name' | 'description' | 'shapeData'>
}
/** One host owns permission, placement, revision checks and content history.
 * Reads use current host content coordinates, with a stable local basis. */
export interface ShapeHandleHost {
  smartArtWorkerFactory?: () => Worker
  hostType: number; unitId: string; subUnitId: string
  userId(): string
  read(id: string): ShapeRenderInput | null
  list(): readonly ShapeRenderInput[]
  patch(id: string, patch: ShapeHandlePatch): boolean
  remove(id: string): boolean
  arrange(id: string, type: 'front' | 'forward' | 'backward' | 'back', zOrder?: number): boolean
  convertSmartArt(id: string, ids: readonly string[]): boolean
  handle(id: string): FShape | null
  capture?(): unknown
  assertCurrent?(token: unknown): void
}

const copy = <T>(value: T): T => JSON.parse(JSON.stringify(value)) as T
export interface SheetShapeTransform { left: number; top: number; width: number; height: number; rotation: number; flipX: boolean; flipY: boolean }
export interface SheetShapePublicCreateInput { shapeType: string; transform?: Partial<SheetShapeTransform>; shapeData?: SheetShapePublicRecord; name?: string; description?: string; visible?: boolean; selectable?: boolean }
export interface SheetShapePublicUpdateInput extends Partial<SheetShapePublicCreateInput> { smartArtOperations?: readonly (SheetSmartArtOperation | SheetShapePublicRecord)[] }
export interface SheetShapeSvgOptions { pathData: string; width?: number; height?: number; fill?: SheetShapePresetGeometry['paths'][number]['fill']; stroke?: boolean }
const publicTextDirections = { horizontal: 'horz', vertical: 'vert', vertical270: 'vert270', stacked: 'wordArtVert', eastAsianVertical: 'eaVert', mongolianVertical: 'mongolianVert', wordArtVerticalRtl: 'wordArtVertRtl' } as const
const publicAutoFits = { none: 'noAutoFit', shrink: 'normAutoFit', resize: 'spAutoFit' } as const
export interface ShapeTextBoxOptions {
  textDirection?: NonNullable<SheetShapeText['direction']> | typeof publicTextDirections[keyof typeof publicTextDirections]
  autoFitType?: NonNullable<SheetShapeText['autoFit']> | typeof publicAutoFits[keyof typeof publicAutoFits]
  textWrap?: 'none' | 'square' | boolean
  padding?: Partial<NonNullable<SheetShapeText['padding']>>
}
const encodeDocument = (document: DocumentModel): SheetShapePublicRecord => documentToPublicSnapshot({ ...document, id: document.id ?? 'shape-text' })
const decodeDocument = (snapshot: SheetShapePublicRecord): DocumentModel => documentFromPublicInput(snapshot, createBlankDocument())
const publicOptions = { encodeDocument }, inputOptions = { decodeDocument }
const publicTextFields = ['dataModel', 'isRichText', 'isHorizontal', 'textDirection', 'autoFitType', 'textWrap', 'verticalOverflow', 'outerShadow', 'glow', 'reflection', 'softEdge', 'scene3d', 'shape3d', 'officeTextGeometry'] as const
function smartArtInputText(value: unknown): SheetShapeText {
  if (value && typeof value === 'object' && publicTextFields.some(key => Object.hasOwn(value, key))) return sheetShapeTextFromPublic(value, inputOptions)
  return normalizeSheetShapeData({ version: 1, text: value }).text!
}
function transform(shape: ShapeRenderInput): SheetShapeTransform { return shapeAffineTransform(shape) }
function required<T>(value: T | null | undefined): T { if (value === null || value === undefined) throw new SheetShapeError('SHEET_SHAPE_NOT_FOUND', '形状对象已移除。'); return value }
function enumValue<T>(values: readonly T[], input: number, label: string): T { const value = values[input]; if (value === undefined) throw new SheetShapeError('SHEET_SHAPE_ENUM', `${label}无效。`); return value }

/** Detached text authoring value. No mutation reaches a Shape until setRichText. */
export class FShapeRichTextValue {
  private value: SheetShapeText;
  constructor(value: SheetShapeText) {
    this.value = value;
     this.value = normalizeSheetShapeData({ version: 1, text: value }).text! }
  copy(): FShapeRichTextValue { return new FShapeRichTextValue(this.value) }
  getData(): SheetShapeText { return copy(this.value) }
  getPlainText(): string { return this.value.text }
  text(text: string, style: Partial<Omit<SheetShapeTextRun, 'text'>> = {}): this { assertSheetShapeJson({ text, style }); const runs = this.value.runs ?? [{ text: this.value.text }]; runs.push({ ...style, text }); this.value = { ...this.value, text: this.value.text + text, runs }; delete this.value.document; return this }
  link(text: string, url: string): this { return this.text(text, { hyperlink: url }) }
  getLinks(): Array<{ rangeId: string; start: number; end: number; url: string }> { let offset = 0; return (this.value.runs ?? []).flatMap((run, index) => { const start = offset; offset += run.text.length; return run.hyperlink ? [{ rangeId: `run-${index}`, start, end: offset, url: run.hyperlink }] : [] }) }
  updateLink(rangeId: string, url: string): this { const index = Number(rangeId.replace(/^run-/, '')); const run = this.value.runs?.[index]; if (!run) throw new RangeError('形状文字链接不存在。'); run.hyperlink = url; return this }
  getDocument(): DocumentModel | undefined { return this.value.document ? copy(this.value.document) : undefined }
}

/** Live handle. Every getter re-resolves its owner and every write delegates to
 * the same registered command used by Canvas, Ribbon and the format panel. */
export class FShape {
  readonly unitId: string; readonly subUnitId: string
  protected readonly host: ShapeHandleHost;
  protected readonly shapeId: string;
  constructor(host: ShapeHandleHost, shapeId: string) {
    this.host = host; this.shapeId = shapeId;
     this.unitId = host.unitId; this.subUnitId = host.subUnitId }
  protected read() { const shape = this.host.read(this.shapeId); return shape ? { shape } : null }
  protected patch(patch: ShapeHandlePatch): this { this.host.patch(this.shapeId, patch); return this }
  protected data(): SheetShapeData { return required(this.read()).shape.shapeData ?? { version: 1 } }
  protected paint(patch: Partial<SheetShapeData>): this { assertSheetShapeJson(patch); return this.patch({ shapeData: normalizeSheetShapeData({ ...this.data(), ...patch }) }) }
  protected textPatch(patch: Partial<SheetShapeText>): this { const before = this.data(); return this.paint({ text: patchSheetShapeText(before.text ?? { text: '' }, patch, this.host.userId()) }) }
  protected smart(operation: SheetSmartArtOperation): this { assertSheetShapeJson(operation); const shape=required(this.read()).shape, options={userId:this.host.userId(),theme:sheetSmartArtThemeFromShape(shape)};let data = applySheetSmartArtOperation(required(shape.shapeData?.smartArt), operation,options); if (data.structureDirty) data = layoutSheetSmartArt(data,{...options,...data.viewport}); return this.paint({ smartArt: data }) }
  isConnectorShape(): boolean { const shape = this.read()?.shape; return !!shape && (!!shape.shapeData?.connector || shape.source.kind === 'preset' && /Connector/.test(shape.source.preset)) }
  getId(): string { return this.shapeId }
  getName(): string | undefined { return this.read()?.shape.name }
  setName(name?: string): this { return this.patch(name === undefined ? { clear: ['name'] } : { name }) }
  getDescription(): string | undefined { return this.read()?.shape.description }
  setDescription(description?: string): this { return this.patch(description === undefined ? { clear: ['description'] } : { description }) }
  getHostType(): number { return this.host.hostType }
  getShapeType(): string | null { const shape = this.read()?.shape; return shape ? shape.source.kind === 'preset' ? shape.source.preset : 'none' : null }
  getShapeData(): SheetShapePublicRecord | null { const shape = this.read()?.shape; return shape ? sheetShapeToPublicSnapshot(shape, publicOptions).shapeData : null }
  isSmartArt(): boolean { return !!this.read()?.shape.shapeData?.smartArt }
  getSmartArtData(): SheetShapePublicRecord | null { const data = this.read()?.shape.shapeData?.smartArt; return data ? sheetSmartArtToPublic(data, publicOptions) : null }
  setSmartArtData(data: SheetSmartArtData | SheetShapePublicRecord): this { assertSheetShapeJson(data); return this.paint({ smartArt: Object.hasOwn(data, 'presentationOrder') ? normalizeSheetSmartArt(data as SheetSmartArtData) : sheetSmartArtFromPublic(data, inputOptions) }) }
  insertSmartArtNode(input: SheetSmartArtInsert | { node: SheetShapePublicRecord; targetNodeId?: string; position: SheetSmartArtInsert['position'] }): this {
    assertSheetShapeJson(input)
    const node = input.node, nodeText = node.text, publicNode = node.role === 'content' || node.fontSizeMode === 'auto' || nodeText && typeof nodeText === 'object' && publicTextFields.some(key => Object.hasOwn(nodeText, key))
    return this.smart({ kind: 'insert', input: { ...input, node: publicNode ? sheetSmartArtNodeFromPublic(node, inputOptions) : { ...node as SheetSmartArtNode, text: smartArtInputText(nodeText) } } })
  }
  deleteSmartArtNode(nodeId: string): this { return this.smart({ kind: 'delete', nodeId }) }
  moveSmartArtNode(input: SheetSmartArtMove): this { return this.smart({ kind: 'move', input }) }
  promoteSmartArtNode(nodeId: string): this { return this.smart({ kind: 'promote', nodeId }) }
  demoteSmartArtNode(nodeId: string): this { return this.smart({ kind: 'demote', nodeId }) }
  updateSmartArtNode(nodeId: string, update: Partial<Pick<SheetSmartArtNode, 'fontSizeMode' | 'role' | 'text'>> | SheetShapePublicRecord): this {
    assertSheetShapeJson(update)
    const changed: Partial<Pick<SheetSmartArtNode, 'fontSizeMode' | 'role' | 'text'>> = {}
    if (update.role !== undefined) { const role = update.role === 'content' ? 'node' : update.role; if (role !== 'node' && role !== 'assistant') throw new SheetShapeError('SHEET_SHAPE_ENUM', 'SmartArt节点角色无效。'); changed.role = role }
    if (update.fontSizeMode !== undefined) { const mode = update.fontSizeMode === 'auto' ? 'automatic' : update.fontSizeMode; if (mode !== 'automatic' && mode !== 'manual') throw new SheetShapeError('SHEET_SHAPE_ENUM', 'SmartArt字体模式无效。'); changed.fontSizeMode = mode }
    if (update.text !== undefined) changed.text = smartArtInputText(update.text)
    return this.smart({ kind: 'node', nodeId, update: changed })
  }
  setSmartArtDirection(direction: 'leftToRight' | 'rightToLeft' | 'ltr' | 'rtl'): this { if (!['leftToRight', 'rightToLeft', 'ltr', 'rtl'].includes(direction)) throw new SheetShapeError('SHEET_SHAPE_ENUM', 'SmartArt方向无效。'); return this.smart({ kind: 'direction', direction: direction === 'rtl' || direction === 'rightToLeft' ? 'rtl' : 'ltr' }) }
  setSmartArtLayout(id: string, category = ''): this { return this.smart({ kind: 'layout', id, category }) }
  setSmartArtQuickStyle(id: string): this { return this.smart({ kind: 'quickStyle', id }) }
  setSmartArtColorStyle(id: string): this { return this.smart({ kind: 'colorStyle', id }) }
  updateSmartArtNodeText(nodeId: string, text: string): this { return this.smart({ kind: 'nodeText', nodeId, text }) }
  updateSmartArtPresentationText(id: string, text: SheetShapePublicRecord, options: { fontSizeChanged?: boolean; fontSizeNodeId?: string } = {}): this { return this.smart(copy({ kind: 'presentationText', id, text: sheetShapeTextFromPublic(text, inputOptions), ...options })) }
  replaceSmartArtPresentationImage(id: string, source: string): this { return this.smart({ kind: 'presentationImage', id, resource: sheetImageResourceFromDataUrl(source) }) }
  resetSmartArt(): this { return this.smart({ kind: 'reset' }) }
  async applySmartArtOperationsAsync(operations:readonly (SheetSmartArtOperation|SheetShapePublicRecord)[],options:Pick<SmartArtComputeOptions,'signal'|'memoryBudgetBytes'|'timeoutMs'>={}):Promise<this>{
    assertSheetShapeJson(operations)
    const token=this.host.capture?.(),shape=required(this.read()).shape,signature=JSON.stringify(shape),userId=this.host.userId(),service=new SheetSmartArtComputeService(this.host.smartArtWorkerFactory),current=()=>{this.host.assertCurrent?.(token);if(this.host.userId()!==userId||JSON.stringify(this.read()?.shape)!==signature)throw new SheetShapeError('SHEET_SHAPE_STALE','SmartArt计算期间作者或宿主已变化。')}
    try{const result=await service.run(required(shape.shapeData?.smartArt),operations.map(operation=>sheetSmartArtOperationFromPublic(operation,inputOptions)),{...options,documentId:this.unitId,userId,theme:sheetSmartArtThemeFromShape(shape),assertCurrent:current});current();return this.paint({smartArt:result.data})}finally{service.dispose()}
  }
  async replaceSmartArtPresentationImageAsync(id: string, source: string, options: { signal?: AbortSignal } = {}): Promise<this> {
    const token = this.host.capture?.(), signature = JSON.stringify(required(this.read()).shape), user = this.host.userId(), resource = await prepareSheetImageUrl(source, options)
    this.host.assertCurrent?.(token)
    if (options.signal?.aborted || this.host.userId() !== user || JSON.stringify(this.read()?.shape) !== signature) throw new SheetShapeError('SHEET_SHAPE_STALE', '图片准备期间SmartArt或宿主已变化。')
    return this.smart({ kind: 'presentationImage', id, resource })
  }
  updateSmartArtPresentationShape(id: string, update: Partial<Pick<SheetSmartArtPresentationShape, 'data' | 'geometry' | 'source'>> & { shapeData?: SheetShapePublicRecord; transform?: SheetSmartArtPresentationShape['geometry'] }): this { assertSheetShapeJson(update); if (update.data && update.shapeData || update.geometry && update.transform) throw new SheetShapeError('SHEET_SHAPE_SMARTART', 'SmartArt呈现对象不能同时提交两种数据或变换表示。'); return this.smart({ kind: 'presentation', id, update: copy({ ...sheetSmartArtPresentationUpdateFromPublic(update,inputOptions), ...(update.data?{data:update.data}:{}),...(update.geometry?{geometry:update.geometry}:{}),...(update.source?{source:update.source}:{}) }) }) }
  convertSmartArtToShapes(): FShape[] { const data = required(this.data().smartArt), ids = data.presentationOrder.map(() => crypto.randomUUID()); return this.host.convertSmartArt(this.shapeId, ids) ? ids.map(id => required(this.host.handle(id))) : [] }
  getSnapshot(): SheetShapePublicRecord | null { const state = this.read(); return state ? copy({ hostType: this.getHostType(), unitId: this.unitId, subUnitId: this.subUnitId, shapeId: this.shapeId, shapeType: this.getShapeType(), shapeData: this.getShapeData(), name: state.shape.name, description: state.shape.description, visible: state.shape.visible !== false, selectable: state.shape.selectable !== false, transform: this.getTransform() }) : null }
  getTransform(): SheetShapeTransform | null { const state = this.read(); return state ? transform(state.shape) : null }
  isVisible(): boolean { return this.read()?.shape.visible !== false && !!this.read() }
  setVisible(visible: boolean): this { return this.patch({ visible }) }
  isSelectable(): boolean { return this.read()?.shape.selectable !== false && !!this.read() }
  setSelectable(selectable: boolean): this { return this.patch({ selectable }) }
  getText(): FShapeText { return new FShapeText(this.host, this.shapeId) }
  isCustomShape(): boolean { return this.read()?.shape.source.kind !== 'preset' && !!this.read() }
  getCustomGeometry(): SheetShapePublicRecord | null { const source = this.read()?.shape.source; return !source || source.kind === 'preset' ? null : sheetShapeGeometryToPublic(source.kind === 'custom' ? source.geometry : parseSheetShapeSvgPath(source.path, source.viewBox)) }
  setShapeType(shapeType: string): this { const shape = required(this.read()).shape; return this.patch(copy({ source: { kind: 'preset', preset: shapeType }, ...(shape.shapeData?.smartArt && shapeType !== 'smartArt' ? { shapeData: { ...shape.shapeData, smartArt: undefined } } : {}) })) }
  setShapeData(shapeData: SheetShapePublicRecord): this { assertSheetShapeJson(shapeData); return this.patch({ shapeData: sheetShapeDataFromPublic({ ...this.getShapeData(), ...shapeData }, inputOptions) }) }
  setTransform(input: Partial<SheetShapeTransform>): this {
    const state = required(this.read()), next = shapeWithAffineTransform(state.shape, input)
    return this.patch({ geometry: next.geometry, metadata: next.metadata! })
  }
  setSize(width: number, height: number): this { return this.setTransform({ width, height }) }
  setRotation(rotation: number): this { return this.setTransform({ rotation }) }
  setAbsolutePosition(left: number, top: number): this { return this.setTransform({ left, top }) }
  setCustomGeometry(value: SheetShapePublicRecord | SheetShapePresetGeometry): this { return this.patch({ source: { kind: 'custom', geometry: 'paths' in value ? value as SheetShapePresetGeometry : sheetShapeGeometryFromPublic(value) } }) }
  setCustomGeometryFromSvgPath(options: SheetShapeSvgOptions): this { assertSheetShapeJson(options); const frame = required(this.getTransform()), geometry = parseSheetShapeSvgPath(options.pathData, { left: 0, top: 0, width: options.width ?? frame.width, height: options.height ?? frame.height }); for (const path of geometry.paths) { if (options.fill !== undefined) path.fill = options.fill; if (options.stroke !== undefined) path.stroke = options.stroke }; return this.setCustomGeometry(geometry) }
  getConnectionSites(): Array<{ x: number; y: number; index: number; ang: number }> { const shape = this.read()?.shape; return shape ? sheetShapeGeometry(shape)?.connections.map((site, index) => ({ x: site.x, y: site.y, index, ang: site.angle * 60000 })) ?? [] : [] }
  getStartConnectInfo(): { shapeId: string; cxnIndex: number } | null { const point = this.read()?.shape.shapeData?.connector?.start; return point?.shapeId === undefined ? null : { shapeId: point.shapeId, cxnIndex: point.connectionIndex! } }
  getEndConnectInfo(): { shapeId: string; cxnIndex: number } | null { const point = this.read()?.shape.shapeData?.connector?.end; return point?.shapeId === undefined ? null : { shapeId: point.shapeId, cxnIndex: point.connectionIndex! } }
  getAdjustHandles() { const shape = this.read()?.shape; return shape ? shapeAdjustmentHandles(shape) : [] }
  setAdjustValues(adjustValues: Record<string, number>): this { return this.patch({ source: shapeWithAdjustmentValues(required(this.read()).shape, adjustValues).source }) }
  resetAdjustValues(): this { const source = required(this.read()).shape.source; return source.kind === 'path' ? this : this.patch({ source: { ...source, adjustments: {} } }) }
  setSolidFill(color: string, opacity = 1): this { return this.paint({ fill: { kind: 'solid', color, opacity } }) }
  setGradientFill(gradientType: number, stops: NonNullable<SheetShapeFill['gradient']>['stops'], angle = 0): this { return this.paint({ fill: { kind: 'gradient', gradient: { kind: enumValue(['linear', 'radial', 'angular', 'diamond'] as const, gradientType - 1, '渐变类型'), angle, stops } } }) }
  setImageFill(source: string, _sourceType?: string, options: SheetShapePublicRecord = {}): this { assertSheetShapeJson(options); return this.paint({ fill: sheetShapeDataFromPublic({ fill: { fillType: 5, fillImageSource: source, ...options } }).fill! }) }
  async setImageFillAsync(source: string, options: { signal?: AbortSignal; name?: string } = {}): Promise<this> {
    const token = this.host.capture?.(), signature = JSON.stringify(required(this.read()).shape), user = this.host.userId(), resource = await prepareSheetImageUrl(source, options)
    this.host.assertCurrent?.(token)
    if (options.signal?.aborted || this.host.userId() !== user || JSON.stringify(this.read()?.shape) !== signature) throw new SheetShapeError('SHEET_SHAPE_STALE', '图片准备期间形状或宿主已变化。')
    return this.paint({ fill: { kind: 'picture', picture: { resource, mode: 'stretch' } } })
  }
  setNoneFill(): this { return this.paint({ fill: { kind: 'none' } }) }
  setStroke(stroke: SheetShapePublicRecord): this { assertSheetShapeJson(stroke); const current = sheetShapeDataToPublic(this.data(), publicOptions).stroke; return this.paint({ stroke: sheetShapeDataFromPublic({ stroke: { ...current as SheetShapePublicRecord, ...stroke } }).stroke! }) }
  setStrokeColor(color: string): this { return this.setStroke({ color, officeFill: null }) }
  setStrokeWidth(width: number): this { return this.setStroke({ width }) }
  setStrokeOpacity(opacity: number): this { return this.setStroke({ opacity, officeFill: null }) }
  setStrokeLineDashType(dashType: number): this { return this.setStroke({ dashType }) }
  setStrokeLineJoinType(lineJoinType: number): this { return this.setStroke({ lineJoinType }) }
  setStrokeLineCapType(capType: number): this { return this.setStroke({ capType }) }
  setStrokeLineType(lineStrokeType: number): this { return this.setStroke({ lineStrokeType, officeFill: null }) }
  update(input: SheetShapePublicUpdateInput): this {
    // Optional top-level name/description undefined retains the public clear
    // contract. Nested accessors, undefined and non-finite data are rejected.
    if (!input || typeof input !== 'object' || Array.isArray(input) || ![Object.prototype, null].includes(Object.getPrototypeOf(input)) || Object.getOwnPropertySymbols(input).length) throw new SheetShapeError('SHEET_SHAPE_INPUT', '形状更新必须使用普通数据对象。')
    const descriptors = Object.getOwnPropertyDescriptors(input), accepted: SheetShapePublicUpdateInput = {}
    for (const [key, descriptor] of Object.entries(descriptors)) {
      if (!['shapeType', 'shapeData', 'transform', 'name', 'description', 'visible', 'selectable', 'smartArtOperations'].includes(key)) throw new SheetShapeError('SHEET_SHAPE_INPUT', '未知形状更新字段。')
      if (!descriptor.enumerable || !('value' in descriptor)) throw new SheetShapeError('SHEET_SHAPE_INPUT', '形状更新必须使用普通数据字段。')
      if (descriptor.value !== undefined) Object.defineProperty(accepted, key, { value: descriptor.value, enumerable: true })
    }
    assertSheetShapeJson(accepted)
    const state = required(this.read()), patch: ShapeHandlePatch = {}
    if (accepted.shapeData) patch.shapeData = sheetShapeDataFromPublic(accepted.shapeData, inputOptions)
    if (accepted.shapeType) patch.source = { kind: 'preset', preset: accepted.shapeType }
    for (const key of ['name', 'description', 'visible', 'selectable'] as const) if (Object.hasOwn(descriptors, key)) {
      if (descriptors[key]!.value === undefined && (key === 'name' || key === 'description')) (patch.clear ??= []).push(key)
      else if (descriptors[key]!.value !== undefined) Object.assign(patch, { [key]: descriptors[key]!.value })
    }
    if (accepted.smartArtOperations) {
      let data = required((patch.shapeData ?? state.shape.shapeData)?.smartArt)
      const options={userId:this.host.userId(),theme:sheetSmartArtThemeFromShape(state.shape)}
      for (const operation of accepted.smartArtOperations) data = applySheetSmartArtOperation(data, sheetSmartArtOperationFromPublic(operation, inputOptions),options)
      patch.shapeData = { ...patch.shapeData ?? state.shape.shapeData ?? { version: 1 }, smartArt: data.structureDirty ? layoutSheetSmartArt(data,{...options,...data.viewport}) : data }
    }
    if (accepted.transform) {
      const next = shapeWithAffineTransform(state.shape, accepted.transform)
      patch.geometry = next.geometry; patch.metadata = next.metadata!
    }
    return this.patch(patch)
  }
  remove(): boolean { return this.host.remove(this.shapeId) }
  protected arrange(arrangeType: 'front' | 'forward' | 'backward' | 'back', zOrder?: number): this { this.host.arrange(this.shapeId, arrangeType, zOrder); return this }
  bringToFront(): this { return this.arrange('front') }
  bringForward(): this { return this.arrange('forward') }
  sendBackward(): this { return this.arrange('backward') }
  sendToBack(): this { return this.arrange('back') }
  setZOrder(index: number): this { return this.arrange('front', index) }
}

export class FConnectorShape extends FShape {
  private connector() { const state = required(this.read()), data = state.shape.shapeData?.connector, { width, height } = state.shape.geometry; return data ?? { start: { x: 0, y: 0 }, end: { x: width, y: height }, routing: state.shape.source.kind === 'preset' && state.shape.source.preset.startsWith('curved') ? 'curved' as const : state.shape.source.kind === 'preset' && state.shape.source.preset.startsWith('bent') ? 'orthogonal' as const : 'straight' as const } }
  private worldRoute(): Array<{ x: number; y: number }> | null {
    const state = this.read()
    if (!state) return null
    const geometry = state.shape.geometry, shapes = this.host.list(), route = resolveSheetShapeConnectorRoute(state.shape, this.connector(), { shapes })
    return route.map(point => drawingAffinePoint(geometry.matrix, point.x, point.y))
  }
  private localPoint(point: { x: number; y: number }): { x: number; y: number } {
    assertSheetShapeJson(point)
    if (typeof point.x !== 'number' || typeof point.y !== 'number') throw new SheetShapeError('SHEET_SHAPE_ENDPOINT', '连接端点必须包含有限坐标。')
    const geometry = required(this.read()).shape.geometry
    return drawingAffinePoint(invertDrawingAffine(geometry.matrix), point.x, point.y)
  }
  private endpoint(start: boolean) {
    const points = this.worldRoute()
    if (!points) return null
    const endpoint = this.connector()[start ? 'start' : 'end']
    return { point: { ...(start ? points[0]! : points.at(-1)!) }, binding: endpoint.shapeId === undefined ? null : { shapeId: endpoint.shapeId, cxnIndex: endpoint.connectionIndex! } }
  }
  private arrow(start: boolean): { type: number; size?: number } | null {
    if (!this.read()) return null
    const arrow = this.connector()[start ? 'startArrow' : 'endArrow'] ?? this.data().stroke?.[start ? 'startArrow' : 'endArrow']
    return arrow ? { type: ['none', 'triangle', 'open', 'diamond', 'stealth', 'oval'].indexOf(arrow.kind), ...(arrow.length ? { size: ['small', 'medium', 'large'].indexOf(arrow.length) + 1 } : {}) } : null
  }
  getStartEndpoint() { return this.endpoint(true) }
  getEndEndpoint() { return this.endpoint(false) }
  /** Fixed v1.6.0 returns only intermediate points; endpoints have dedicated getters. */
  getRoutePoints(): Array<{ x: number; y: number }> | null { return this.worldRoute()?.slice(1, -1) ?? null }
  getStartArrow(): { type: number; size?: number } | null { return this.arrow(true) }
  getEndArrow(): { type: number; size?: number } | null { return this.arrow(false) }
  bindStart(shapeId: string, connectionIndex: number): this { const connector = this.connector(); return this.paint({ connector: { ...connector, start: { ...connector.start, shapeId, connectionIndex } } }) }
  bindEnd(shapeId: string, connectionIndex: number): this { const connector = this.connector(); return this.paint({ connector: { ...connector, end: { ...connector.end, shapeId, connectionIndex } } }) }
  unbindStart(): this { return this.setStartPoint(required(this.getStartEndpoint()).point) }
  unbindEnd(): this { return this.setEndPoint(required(this.getEndEndpoint()).point) }
  setStartPoint(point: { x: number; y: number }): this { return this.paint({ connector: { ...this.connector(), start: this.localPoint(point) } }) }
  setEndPoint(point: { x: number; y: number }): this { return this.paint({ connector: { ...this.connector(), end: this.localPoint(point) } }) }
  setRoutePoints(points: Array<{ x: number; y: number }>): this { assertSheetShapeJson(points); return this.paint({ connector: { ...this.connector(), route: points.map(point => this.localPoint(point)) } }) }
  setStartArrow(type: number, size = 2): this { return this.paint({ connector: { ...this.connector(), startArrow: { kind: enumValue(['none', 'triangle', 'open', 'diamond', 'stealth', 'oval'] as const, type, '箭头类型'), width: enumValue(['small', 'medium', 'large'] as const, size - 1, '箭头大小'), length: enumValue(['small', 'medium', 'large'] as const, size - 1, '箭头大小') } } }) }
  setEndArrow(type: number, size = 2): this { return this.paint({ connector: { ...this.connector(), endArrow: { kind: enumValue(['none', 'triangle', 'open', 'diamond', 'stealth', 'oval'] as const, type, '箭头类型'), width: enumValue(['small', 'medium', 'large'] as const, size - 1, '箭头大小'), length: enumValue(['small', 'medium', 'large'] as const, size - 1, '箭头大小') } } }) }
}

export class FShapeText extends FShape {
  getRichText(): FShapeRichTextValue | null { const text = this.read()?.shape.shapeData?.text; return text ? new FShapeRichTextValue(text) : null }
  getPlainText(): string | null { return this.read()?.shape.shapeData?.text?.text ?? null }
  setRichText(value: FShapeRichTextValue | SheetShapeText): this { const text = value instanceof FShapeRichTextValue ? value.getData() : value; return this.paint({ text: normalizeSheetShapeData({ version: 1, text }).text! }) }
  setText(text: string): this { return this.paint({ text: editSheetShapeText(this.data().text ?? { text: '' }, text, this.host.userId()) }) }
  setTextStyle(style: SheetShapePublicRecord): this { assertSheetShapeJson(style); return this.paint({ text: formatSheetShapeText(this.data().text ?? { text: '' }, documentRunStyleFromBody(style), this.host.userId(), style) }) }
  setColor(color: string, opacity = 1): this { return this.textPatch({ color, fill: { kind: 'solid', color, opacity } }) }
  setNoneFill(): this { return this.textPatch({ fill: { kind: 'none' } }) }
  setGradientFill(type: number, stops: NonNullable<SheetShapeFill['gradient']>['stops'], angle = 0): this { return this.textPatch({ fill: { kind: 'gradient', gradient: { kind: enumValue(['linear', 'radial', 'angular', 'diamond'] as const, type - 1, '文字渐变'), stops, angle } } }) }
  setImageFill(source: string, _sourceType?: string, options: SheetShapePublicRecord = {}): this { assertSheetShapeJson(options); return this.textPatch({ fill: sheetShapeDataFromPublic({ fill: { fillType: 5, fillImageSource: source, ...options } }).fill! }) }
  async setImageFillAsync(source: string, options: { signal?: AbortSignal; name?: string } = {}): Promise<this> {
    const token = this.host.capture?.(), signature = JSON.stringify(required(this.read()).shape), user = this.host.userId(), resource = await prepareSheetImageUrl(source, options)
    this.host.assertCurrent?.(token)
    if (options.signal?.aborted || this.host.userId() !== user || JSON.stringify(this.read()?.shape) !== signature) throw new SheetShapeError('SHEET_SHAPE_STALE', '图片准备期间形状文字或宿主已变化。')
    return this.textPatch({ fill: { kind: 'picture', picture: { resource, mode: 'stretch' } } })
  }
  setFontSize(fontSize: number): this { return this.textPatch({ fontSize }) }
  setFontFamily(fontFamily: string): this { return this.textPatch({ fontFamily }) }
  setBold(bold: boolean): this { return this.textPatch({ bold }) }
  setItalic(italic: boolean): this { return this.textPatch({ italic }) }
  setUnderline(underline: boolean): this { return this.textPatch({ underline }) }
  setStrikethrough(strike: boolean): this { return this.textPatch({ strike }) }
  setHorizontalAlign(align: number): this { return this.textPatch({ align: enumValue(['left', 'center', 'right', 'justify', 'distributed'] as const, align - 1, '文字水平对齐') }) }
  setVerticalAlign(align: number): this { return this.textPatch({ verticalAlign: enumValue(['top', 'middle', 'bottom'] as const, align - 1, '文字垂直对齐') }) }
  getTextBoxOptions() { const text = this.read()?.shape.shapeData?.text; return text ? copy({ textDirection: publicTextDirections[text.direction ?? 'horizontal'], autoFitType: publicAutoFits[text.autoFit ?? 'none'], textWrap: text.wrap === false ? 'none' : 'square', padding: text.padding ?? { left: 4, top: 4, right: 4, bottom: 4 } }) : null }
  setTextBoxOptions(options: ShapeTextBoxOptions): this {
    assertSheetShapeJson(options)
    const patch: Partial<SheetShapeText> = {}, decode = <T extends string>(value: string, map: Record<T, string>, label: string): T => {
      const key = Object.entries(map).find(([key, mapped]) => key === value || mapped === value)?.[0]
      if (!key) throw new SheetShapeError('SHEET_SHAPE_TEXT', `${label}无效。`)
      return key as T
    }
    if (options.textDirection !== undefined) patch.direction = decode(options.textDirection, publicTextDirections, '文字方向')
    if (options.autoFitType !== undefined) patch.autoFit = decode(options.autoFitType, publicAutoFits, '文字适应方式')
    if (options.textWrap !== undefined) { if (![true, false, 'none', 'square'].includes(options.textWrap)) throw new SheetShapeError('SHEET_SHAPE_TEXT', '文字换行方式无效。'); patch.wrap = options.textWrap === true || options.textWrap === 'square' }
    if (options.padding) patch.padding = { left: 4, top: 4, right: 4, bottom: 4, ...this.data().text?.padding, ...options.padding }
    return this.textPatch(patch)
  }
}
