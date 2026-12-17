import { DocDrawingKind, DocInputKind, DocWrapStyle } from '../domain/document-kinds'
import { ChartStyleBuilder, ChartStyleFacade, type ChartStyleDraft, type ChartStylePatch } from './chart-style'
import type { FDocument } from './facade'
import type { CellScalar, ChartType, ChartRelationLayout, WorkbookModel } from '../domain/model'
import type { DocumentDrawingChartDTO } from '../domain/document-charts'
import type { DocumentShapeParagraphAnchorInput, DocumentShapePlacement } from '../domain/document-shapes'
import { cloneModel } from '../domain/serialization'
import { drawingAffineFromFrame, normalizeDrawingAffineGeometry } from '../domain/drawing-affine'
import { documentChartPermissionTargets, normalizeDocumentCharts } from '../features/document/charts/document-chart-model'
import { documentChartDataFromValues, documentChartDataToValues, documentChartResourceIds, type DocumentChartDataEditMode } from '../features/document/charts/document-chart-resources'
import { documentChartReplacementPatch } from '../features/document/charts/document-chart-settings'
import { canEditDocumentChartEmbeddedWorkbook, openDocumentChartEmbeddedWorkbook, applyDocumentChartEmbeddedWorkbook,
  canRefreshDocumentChartFromWorkbook, loadDocumentChartWorkbookData,
  documentChartWithLinkedData, linkedDocumentChartWorkbook, loadDocumentChartLinkedWorkbookData, type DocumentChartLinkReader,
  canRefreshDocumentChartFromEmbeddedWorkbook, loadDocumentChartEmbeddedWorkbookData } from '../features/document/charts/document-chart-workbook-refresh'
import { encodeDocumentChartPatch, type DocumentChartPatch } from '../features/document/charts/document-chart-patch'
import { assertDocumentChartEditable } from '../features/document/commands/document-chart-commands'
import type { OfficeParserClient } from '../services/wasmAdapter'
import { resolveChartType } from '../features/charts/chart-catalog'
import { describeChartConfiguration } from '../features/charts/chart-description'
import { layoutChartData } from '../features/charts/chart-layout'
import { drawDocumentChart, documentChartRenderInput } from '../features/document/charts/document-chart-render'
import { projectChartRecords } from '../features/charts/chart-record-projection'
import { assertDocumentPermission } from '../features/document/permissions/document-permissions'
import { assertDocumentWatermarkJson } from '../features/document/watermark/document-watermark-model'
import { documentTableApiScope, documentTableApiSelection, type DocumentTableApiScope } from './document-table-scope'
import { documentSegmentIdForHost } from './document-segments'
import { documentSelectionAtPublicBodyRange } from './document-public-body'
import { runText, textTargets, type DocumentSelection } from '../features/document/model/document-model'
import { drawingDescendants, indexDrawingState, readDrawingState } from '../features/drawing-groups/drawing-group-model'

export type DocumentChartInsertAnchor =
  | { kind: 'selection'; segmentId?: string }
  | { kind: 'bodyOffset'; offset: number; segmentId?: string }
  | { kind: 'paragraph'; index: number; where?: 'before' | 'after'; segmentId?: string }
  | { kind: 'textRange'; startOffset: number; endOffset?: number; collapsed?: boolean; segmentId?: string }
export interface DocumentChartLayoutSpec {
  width?: number; height?: number; layoutType?: 0 | 1 | 3 | 6; position?: { x: number; y: number }
}
export interface DocumentChartInfo {
  config: ChartStyleDraft
  dataSource: { values: CellScalar[][] }
  position?: { x: number; y: number }
  size?: { width: number; height: number }
  anchor?: DocumentChartInsertAnchor
  layoutType?: 0 | 1 | 3 | 6
}
interface DocumentChartDraft extends ChartStyleDraft {
  dataSource?: { values: CellScalar[][] }
  position?: { x: number; y: number }
  size: { width: number; height: number }
  anchor?: DocumentChartInsertAnchor
  layoutType: 0 | 1 | 3 | 6
}
function size(width: number, height: number): { width: number; height: number } {
  normalizeDrawingAffineGeometry(drawingAffineFromFrame({ left: 0, top: 0, width, height }))
  return { width, height }
}
function position(x: number, y: number): { x: number; y: number } {
  if (!Number.isFinite(x) || !Number.isFinite(y) || Math.abs(x) > 10_000_000 || Math.abs(y) > 10_000_000) throw new RangeError('图表浮动位置无效。')
  return { x, y }
}
function wrapping(layout: DocumentChartLayoutSpec['layoutType']): DocumentShapePlacement['wrappingStyle'] {
  if (layout === undefined || layout === 0) return 'inline'
  if (layout === 1) return 'inFrontOfText'
  if (layout === 3) return 'wrapSquare'
  if (layout === 6) return 'wrapTopAndBottom'
  throw new RangeError('图表不提供轮廓环绕数据。')
}
function layoutType(placement: DocumentShapePlacement): 0 | 1 | 3 | 6 {
  return placement.wrappingStyle === DocWrapStyle.Inline ? 0 : placement.wrappingStyle === DocWrapStyle.WrapSquare ? 3 : placement.wrappingStyle === DocWrapStyle.WrapTopAndBottom ? 6 : 1
}
function presentation(chart: DocumentDrawingChartDTO): ChartStyleDraft {
  return cloneModel({ type: chart.type, title: chart.title, subtitle: chart.subtitle, theme: chart.theme, palette: chart.palette, options: chart.options, legend: chart.legend,
    categoryField: chart.categoryField, valueFields: chart.valueFields, seriesToCategory: chart.seriesToCategory, xAxis: chart.xAxis, yAxis: chart.yAxis })
}

/** Detached builder: all semantic/style setters share the Sheets implementation. */
export class DocumentChartBuilder extends ChartStyleBuilder<DocumentChartDraft> {
  constructor(type: ChartType, info?: DocumentChartInfo) {
    resolveChartType(type)
    const { config, ...host } = info ? cloneModel(info) : { config: undefined }
    super({ size: { width: 480, height: 320 }, layoutType: 0, ...config, ...host, type })
  }
  setSource(values: CellScalar[][] | { values: CellScalar[][] }): this {
    assertDocumentWatermarkJson(values)
    const data = documentChartDataFromValues(Array.isArray(values) ? values : values.values)
    this.value = { ...this.value, dataSource: { values: documentChartDataToValues(data) } }; return this
  }
  setPosition(anchor: DocumentChartInsertAnchor): this { assertDocumentWatermarkJson(anchor); this.value = { ...this.value, anchor: cloneModel(anchor) }; return this }
  setAbsolutePosition(x: number, y: number): this { this.value = { ...this.value, position: position(x, y) }; return this }
  setSize(width: number, height: number): this { this.value = { ...this.value, size: size(width, height) }; return this }
  setInline(): this { this.value = { ...this.value, layoutType: 0 }; return this }
  setFloating(): this { this.value = { ...this.value, layoutType: 3 }; return this }
  setLayout(layout: DocumentChartLayoutSpec | ChartRelationLayout): this {
    if (typeof layout === 'string') return super.setLayout(layout)
    assertDocumentWatermarkJson(layout)
    const type = layout.layoutType ?? this.value.layoutType; wrapping(type)
    this.value = { ...this.value, layoutType: type, size: size(layout.width ?? this.value.size.width, layout.height ?? this.value.size.height),
      ...(layout.position ? { position: position(layout.position.x, layout.position.y) } : {}) }; return this
  }
  build(): DocumentChartInfo {
    const { dataSource, position: at, size: dimensions, anchor, layoutType: type, ...config } = this.value
    if (!dataSource) throw new TypeError('图表需要数据源。')
    const data = documentChartDataFromValues(dataSource.values), numeric = data.fields.map((_field, index) => index).filter(index => data.records.some(row => typeof row[index] === 'number'))
    return cloneModel({ config: { ...config, categoryField: config.categoryField ?? 0, valueFields: config.valueFields ?? numeric.filter(index => index !== (config.categoryField ?? 0)),
      legend: config.legend ?? { visible: true, position: 'bottom' }, xAxis: config.xAxis ?? { scaleType: 'linear' }, yAxis: config.yAxis ?? { scaleType: 'linear' } },
      dataSource, position: at, size: dimensions, anchor, layoutType: type })
  }
}

function read(document: FDocument, drawingId: string): DocumentDrawingChartDTO {
  const chart = document.getModel().charts?.find(chart => chart.id === drawingId)
  if (!chart) throw new RangeError('文档图表已删除。')
  assertDocumentPermission(document.getModel().permissionRules ?? [], { documentId: document.id, userId: document.getCurrentUserId() }, 'view', documentChartPermissionTargets(document.getModel(), drawingId))
  return chart
}
function execute(document: FDocument, chart: DocumentDrawingChartDTO, command: Parameters<FDocument['executeCommand']>[0]): boolean {
  const segmentId = chart.placement.host ? documentSegmentIdForHost(document.getModel(), chart.placement.host) : '', scope = documentTableApiScope(document, segmentId)
  return document.executeCommand({ ...command, ...(scope.host ? { host: { ...scope.host } } : {}) }, documentTableApiSelection(document, scope)).changed
}
export class FDocumentChart extends ChartStyleFacade<DocumentDrawingChartDTO> {
  readonly unitId: string
  private readonly document: FDocument;
  private readonly drawingId: string;
  constructor(document: FDocument, drawingId: string) { super();
    this.document = document; this.drawingId = drawingId;
     this.unitId = document.id }
  protected model(): DocumentDrawingChartDTO { return read(this.document, this.drawingId) }
  getId(): string { return documentChartResourceIds(this.model()).chartId }
  getChartId(): string { return this.getId() }
  getDrawingId(): string { this.model(); return this.drawingId }
  getInfo(): DocumentChartInfo {
    const chart = this.model()
    return cloneModel({ config: presentation(chart), dataSource: { values: documentChartDataToValues(chart.data) }, layoutType: layoutType(chart.placement),
      position: { x: chart.placement.positionH?.posOffset ?? 0, y: chart.placement.positionV?.posOffset ?? 0 }, size: { width: chart.geometry.width, height: chart.geometry.height } })
  }
  getPlacement(): DocumentShapePlacement { return cloneModel(this.model().placement) }
  getDataSource(): { values: CellScalar[][] } { return this.getInfo().dataSource }
  getData() { const chart = this.model(); return cloneModel(projectChartRecords(chart.data, documentChartRenderInput(chart))) }
  resolveData() { return this.getData() }
  getLayout() { const chart = this.model(), input = documentChartRenderInput(chart); return cloneModel(layoutChartData(projectChartRecords(chart.data, input), input)) }
  getRenderCommands() { return cloneModel(drawDocumentChart(this.model(), {}, this.document.getChartThemeRegistry())) }
  getDescription() { const chart = this.model(); return describeChartConfiguration(chart, { id: this.getId(), fields: Object.fromEntries(chart.data.fields.map((name, index) => [index, name])) }) }
  toBuilder(type: ChartType = this.getType()): DocumentChartBuilder { return new DocumentChartBuilder(type, this.getInfo()) }
  async update(info: ChartStylePatch | DocumentChartInfo): Promise<this> {
    assertDocumentWatermarkJson(info, true, 32 * 1024 * 1024)
    const chart = this.model(), patch: DocumentChartPatch = 'config' in info ? { ...info.config,
      legend: { ...chart.legend, ...info.config.legend },
      xAxis: { ...chart.xAxis, ...info.config.xAxis }, yAxis: { ...chart.yAxis, ...info.config.yAxis },
      data: documentChartDataFromValues(info.dataSource.values),
      ...(info.size ? { geometry: { ...chart.geometry, ...size(info.size.width, info.size.height) } } : {}),
      ...(info.layoutType !== undefined || info.position ? { placement: this.placementPatch(chart, { layoutType: info.layoutType, position: info.position }) } : {}) }
      : { ...info, ...(info.legend ? { legend: { ...chart.legend, ...info.legend } } : {}),
        xAxis: { ...chart.xAxis, ...info.xAxis }, yAxis: { ...chart.yAxis, ...info.yAxis },
        legend: { ...chart.legend, ...info.legend } }
    execute(this.document, chart, { id: 'doc.command.update-chart', chartId: chart.id, ...encodeDocumentChartPatch(patch) }); return this
  }
  async setDataSource(values: CellScalar[][] | { values: CellScalar[][] }, options: { mode?: DocumentChartDataEditMode } = {}): Promise<this> {
    assertDocumentWatermarkJson(values)
    const mode = options.mode ?? 'duplicateIfShared'
    if (!['duplicateIfShared', 'updateShared', 'rejectIfShared'].includes(mode)) throw new TypeError('图表共享数据编辑模式无效。')
    const chart = this.model()
    execute(this.document, chart, { id: 'doc.command.update-chart', chartId: chart.id, dataEditMode: mode, patch: { data: documentChartDataFromValues(Array.isArray(values) ? values : values.values) } }); return this
  }
  canRefreshDataFromWorkbook(): boolean { return canRefreshDocumentChartFromWorkbook(this.model()) }
  canRefreshDataFromLinkedWorkbook(): boolean {
    try {
      const chart = this.model()
      this.assertEmbeddedEdit(chart)
      return !!linkedDocumentChartWorkbook(chart)
    } catch { return false }
  }
  async refreshDataFromLinkedWorkbook(reader: DocumentChartLinkReader,
    options: { signal?: AbortSignal; mode?: DocumentChartDataEditMode } = {}): Promise<boolean> {
    if (typeof reader !== 'function') throw new TypeError('请提供图表外部工作簿读取器。')
    return this.refreshWorkbookSource(undefined, options, reader)
  }
  /** Refresh the native chart bindings from a user-selected file and embed the resulting data in the document. */
  async refreshDataFromWorkbook(file: Parameters<OfficeParserClient['parse']>[0],
    options: { signal?: AbortSignal; mode?: DocumentChartDataEditMode } = {}): Promise<boolean> {
    if (!file) throw new TypeError('请选择要刷新的工作簿。')
    return this.refreshWorkbookSource(file, options)
  }
  canRefreshDataFromEmbeddedWorkbook(): boolean { return canRefreshDocumentChartFromEmbeddedWorkbook(this.model()) }
  async refreshDataFromEmbeddedWorkbook(options: { signal?: AbortSignal; mode?: DocumentChartDataEditMode } = {}): Promise<boolean> {
    return this.refreshWorkbookSource(undefined, options)
  }
  private assertEmbeddedEdit(chart: DocumentDrawingChartDTO): void {
    const document = this.document
    if (!document.canRunChartUpdate()) throw new Error('文档图表当前不可编辑。')
    document.assertCanCopyContent()
    const model = document.getModel(), context = { documentId: document.id, userId: document.getCurrentUserId() }
    assertDocumentChartEditable(model, chart.id, context)
    assertDocumentPermission(model.permissionRules ?? [], context, 'copy', documentChartPermissionTargets(model, chart.id))
  }
  canEditEmbeddedWorkbook(): boolean {
    try {
      const chart = this.model()
      this.assertEmbeddedEdit(chart)
      return canEditDocumentChartEmbeddedWorkbook(chart)
    } catch { return false }
  }
  /** Edit a detached XLSX. Returning false discards the draft without creating history. */
  async editEmbeddedWorkbook(edit: (workbook: WorkbookModel) => void | boolean | Promise<void | boolean>,
    options: { signal?: AbortSignal } = {}): Promise<boolean> {
    if (typeof edit !== 'function') throw new TypeError('请提供嵌入工作簿编辑回调。')
    const document = this.document, chart = this.model(), signal = options.signal
    const baseRevision = document.getModelRevision(), generation = document.getHistoryGeneration(), user = document.getCurrentUserId()
    const assertCurrent = () => {
      signal?.throwIfAborted()
      this.assertEmbeddedEdit(chart)
      if (document.getModelRevision() !== baseRevision || document.getHistoryGeneration() !== generation
        || document.getCurrentUserId() !== user) throw new Error('图表或文档版本已变化。')
    }
    const context = { signal, unitId: document.id, baseRevision, assertCurrent }
    const parser = () => document.createParserClient(), region = document.regionalSettings.region.value
    const workbook = await openDocumentChartEmbeddedWorkbook(chart, parser, context)
    assertCurrent()
    const accepted = await edit(workbook)
    assertCurrent()
    if (accepted === false) return false
    const next = await applyDocumentChartEmbeddedWorkbook(chart, workbook, parser, () => document.createWriterClient(), region, context)
    assertCurrent()
    return execute(document, chart, { id: 'doc.command.update-chart', chartId: chart.id,
      ...encodeDocumentChartPatch(documentChartReplacementPatch(chart, next)) })
  }
  private async refreshWorkbookSource(file: Parameters<OfficeParserClient['parse']>[0] | undefined,
    options: { signal?: AbortSignal; mode?: DocumentChartDataEditMode }, linkedReader?: DocumentChartLinkReader): Promise<boolean> {
    const document = this.document, chart = this.model()
    const baseRevision = document.getModelRevision(), generation = document.getHistoryGeneration(), userId = document.getCurrentUserId()
    const mode = options.mode ?? 'duplicateIfShared'
    if (!['duplicateIfShared', 'updateShared', 'rejectIfShared'].includes(mode)) throw new TypeError('图表共享数据编辑模式无效。')
    const assertCurrent = () => {
      if (document.isDisposed || document.getModelRevision() !== baseRevision || document.getHistoryGeneration() !== generation
        || document.getCurrentUserId() !== userId) throw new Error('图表或文档版本已变化。')
      if (linkedReader) this.assertEmbeddedEdit(chart)
      else assertDocumentChartEditable(document.getModel(), chart.id, { documentId: document.id, userId })
    }
    const context = { signal: options.signal, unitId: document.id, baseRevision, assertCurrent }
    const create = () => document.createParserClient(), region = document.regionalSettings.region.value
    assertCurrent()
    const data = linkedReader ? await loadDocumentChartLinkedWorkbookData(chart, linkedReader, create, region, context)
      : file === undefined ? await loadDocumentChartEmbeddedWorkbookData(chart, create, region, context)
      : await loadDocumentChartWorkbookData(chart, file, create, region, context)
    context.signal?.throwIfAborted()
    assertCurrent()
    if (linkedReader) {
      const next = documentChartWithLinkedData(chart, data)
      return execute(document, chart, { id: 'doc.command.update-chart', chartId: chart.id, dataEditMode: mode,
        ...encodeDocumentChartPatch(documentChartReplacementPatch(chart, next)) })
    }
    return execute(document, chart, { id: 'doc.command.update-chart', chartId: chart.id, dataEditMode: mode, patch: { data } })
  }
  async setSize(width: number, height: number): Promise<this> { return this.updateDrawing({ geometry: { ...this.model().geometry, ...size(width, height) } }) }
  async setAbsolutePosition(x: number, y: number): Promise<this> { return this.setLayout({ position: position(x, y) }) }
  async setInline(): Promise<this> { return this.setLayout({ layoutType: 0 }) }
  async setFloating(): Promise<this> { return this.setLayout({ layoutType: 3 }) }
  async setLayout(layout: DocumentChartLayoutSpec | ChartRelationLayout): Promise<this> {
    if (typeof layout === 'string') return super.setLayout(layout)
    assertDocumentWatermarkJson(layout, true)
    const chart = this.model(), patch: DocumentChartPatch = { placement: this.placementPatch(chart, layout),
      ...(layout.width !== undefined || layout.height !== undefined ? { geometry: { ...chart.geometry, ...size(layout.width ?? chart.geometry.width, layout.height ?? chart.geometry.height) } } : {}) }
    return this.updateDrawing(patch)
  }
  async remove(): Promise<boolean> { const chart = this.model(); return execute(this.document, chart, { id: 'doc.command.remove-chart', chartId: chart.id }) }
  private placementPatch(chart: DocumentDrawingChartDTO, layout: DocumentChartLayoutSpec): DocumentShapePlacement {
    const type = layout.layoutType ?? layoutType(chart.placement), { positionH, positionV, ...placement } = chart.placement
    return { ...placement, wrappingStyle: wrapping(type), ...(type === 0 ? {} : {
      positionH: layout.position ? { relativeFrom: 0, posOffset: position(layout.position.x, layout.position.y).x } : positionH ?? { relativeFrom: 0, posOffset: 0 },
      positionV: layout.position ? { relativeFrom: 1, posOffset: layout.position.y } : positionV ?? { relativeFrom: 1, posOffset: 0 } }) }
  }
  private async updateDrawing(patch: DocumentChartPatch): Promise<this> { const chart = this.model(); execute(this.document, chart, { id: 'doc.command.update-chart', chartId: chart.id, ...encodeDocumentChartPatch(patch) }); return this }
}

function insertion(document: FDocument, anchor: DocumentChartInsertAnchor | undefined): { scope: DocumentTableApiScope; selection: DocumentSelection; at: DocumentShapeParagraphAnchorInput } {
  const current = document.getInputState(), segmentId = anchor?.segmentId ?? (anchor?.kind === 'selection' || !anchor ? current?.location.kind === DocInputKind.Body && current.location.host ? documentSegmentIdForHost(document.getModel(), current.location.host) : '' : ''),
    scope = documentTableApiScope(document, segmentId)
  let selection = documentTableApiSelection(document, scope)
  if (anchor && anchor.kind !== 'selection') {
    if (anchor.kind === 'paragraph') {
      const positions = document.getPublicBodyIndex(segmentId).positions
      if (!Number.isSafeInteger(anchor.index) || anchor.index < 0 || anchor.index >= positions.length || anchor.where !== undefined && !['before', 'after'].includes(anchor.where)) throw new RangeError('图表目标段落无效。')
      const block = positions[anchor.index]!.block, target = textTargets(scope.model).find(target => (target.cellBlockId ?? target.blockId) === block.id)
      if (!target) throw new RangeError('图表段落缺少文字目标。')
      selection = { anchor: { ...target, offset: anchor.where === 'after' ? runText(block.runs).length : 0 }, focus: { ...target, offset: anchor.where === 'after' ? runText(block.runs).length : 0 } }
    } else {
      const start = anchor.kind === 'bodyOffset' ? anchor.offset : anchor.startOffset, end = anchor.kind === 'bodyOffset' ? start : anchor.endOffset ?? start
      if (start !== end || anchor.kind === 'textRange' && anchor.collapsed === false) throw new RangeError('图表插入需要单一折叠文字位置。')
      const found = documentSelectionAtPublicBodyRange(document.getModel(), start, end, scope.host)
      if (!found) throw new RangeError('图表公开锚点不属于真实文字段落。')
      selection = found
    }
  }
  if (selection.anchor.offset !== selection.focus.offset || selection.anchor.blockId !== selection.focus.blockId || selection.anchor.cellBlockId !== selection.focus.cellBlockId || selection.tableSelection) throw new RangeError('图表插入需要单一折叠文字位置。')
  return { scope, selection, at: { paragraphId: selection.focus.cellBlockId ?? selection.focus.blockId, position: 'offset', offset: selection.focus.offset, segmentId } }
}
export async function insertDocumentChart(document: FDocument, info: DocumentChartInfo): Promise<FDocumentChart | null> {
  assertDocumentWatermarkJson(info, true, 32 * 1024 * 1024)
  const { scope, selection, at } = insertion(document, info.anchor), data = documentChartDataFromValues(info.dataSource.values), id = `drawing-${crypto.randomUUID()}`,
    dimensions = size(info.size?.width ?? 480, info.size?.height ?? 320), type = info.layoutType ?? 0, place = wrapping(type), atPosition = position(info.position?.x ?? 0, info.position?.y ?? 0),
    complete = new DocumentChartBuilder(info.config.type, info).build(), chart = normalizeDocumentCharts([{ ...complete.config, id, data, geometry: drawingAffineFromFrame({ left: 0, top: 0, ...dimensions }), revision: 0,
      placement: { anchor: { paragraphId: at.paragraphId, runId: 'pending-chart' }, ...(scope.host ? { host: scope.host } : {}), wrappingStyle: place,
        ...(type === 0 ? {} : { positionH: { relativeFrom: 0, posOffset: atPosition.x }, positionV: { relativeFrom: 1, posOffset: atPosition.y } }) } }])[0]!
  const { anchor: _anchor, host: _host, ...placement } = chart.placement
  const result = document.executeCommand({ id: 'doc.command.insert-chart', chart: { ...chart, placement: { ...placement, anchor: at } }, ...(scope.host ? { host: scope.host } : {}) }, selection)
  return result.changed ? new FDocumentChart(document, id) : null
}
export function getDocumentCharts(document: FDocument): FDocumentChart[] {
  const model = document.getModel(), state = model.drawingState && readDrawingState(model.drawingState), ids = state ? drawingDescendants(indexDrawingState(state), state.rootOrder).filter(ref => ref.kind === DocDrawingKind.Chart).map(ref => ref.id) : (model.charts ?? []).map(chart => chart.id)
  return ids.map(id => { read(document, id); return new FDocumentChart(document, id) })
}
export function getDocumentChart(document: FDocument, id: string): FDocumentChart | null {
  const chart = document.getModel().charts?.find(chart => chart.id === id || documentChartResourceIds(chart).chartId === id)
  if (!chart) return null
  read(document, chart.id); return new FDocumentChart(document, chart.id)
}
