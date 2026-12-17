import { DocInputKind } from '../domain/document-kinds'
import type { DocumentModel } from '../domain/model.ts'
import type { Disposable } from './events.ts'
import type { OfficeStudio } from './office-studio.ts'
import { cloneModel } from '../domain/serialization.ts'
import { cloneDocumentInputSession, sameDocumentInputLocation, type DocumentInputSession } from '../features/document/model/document-input-session.ts'
import { assertDocumentPermission, permissionTargetsForSelection } from '../features/document/permissions/document-permissions.ts'
import { assertDocumentTextSelectionEditable } from '../features/document/services/document-text-formatting.ts'
import { assertDocumentChartEditable, assertDocumentChartInsertAfterBlock } from '../features/document/commands/document-chart-commands.ts'
import { documentModelForBlockHost } from '../features/document/services/document-block-host.ts'
import { assertDocumentWatermarkJson } from '../features/document/watermark/document-watermark-model.ts'
import type { DocumentChartUiInsertRange, DocumentChartUiTarget } from '../features/document/charts/document-chart-ui.ts'
import { documentChartTypeFromPublicValue } from './document-chart-public-config.ts'
import { chartEditPanelCapabilities, normalizeChartEditPanelRoute, type ChartEditPanelRoute } from '../features/charts/chart-edit-panel-route.ts'
import { documentChartSettingsDraft } from '../features/document/charts/document-chart-settings.ts'
import { workbookCommandGuard, workbookCommandParamsSignature } from './workbook-command-guards.ts'
import { runsForTarget, sameTarget } from '../features/document/model/document-model.ts'
import { documentChartAtom } from '../features/document/charts/document-chart-atom.ts'
import { documentShapeAtom } from '../features/document/shapes/document-shape-anchors.ts'
import type { DocumentSelection } from '../features/document/model/document-model.ts'
import { flattenDocumentBody } from '../features/document/services/document-facade.ts'
import { sameDocumentBlockHost } from '../features/document/model/document-block-host.ts'
import { documentChartResourceIds } from '../features/document/charts/document-chart-resources.ts'
import { resolveDocumentSegmentHost } from './document-segments.ts'
import { documentPublicBodyIndex, documentPublicOffsetAtFlat, documentSelectionAtPublicBodyIndexRange, type DocumentPublicBodyIndex } from './document-public-body.ts'

/** Fixed docs-chart-ui@1.6.3 operations; the accepted local ID stays an alias. */
export const DOCUMENT_CHART_UI_COMMANDS = Object.freeze({
  insert: 'doc.operation.open-doc-chart-insert-dialog',
  edit: 'doc.operation.open-doc-chart-editor-dialog',
  legacyEditor: 'doc.operation.open-chart-editor',
})
export type DocumentChartUiCommandId = typeof DOCUMENT_CHART_UI_COMMANDS[keyof typeof DOCUMENT_CHART_UI_COMMANDS]
export type { DocumentChartUiInsertRange, DocumentChartUiTarget } from '../features/document/charts/document-chart-ui.ts'
export interface DocumentChartUiInput {
  unitId?: string
  chartId?: string
  drawingId?: string
  route?: ChartEditPanelRoute
  value?: number
  defaultChartType?: number
  defaultTableText?: string
  insertRange?: DocumentChartUiInsertRange
  expectedRevision?: number
  expectedHistoryGeneration?: number
  inputGeneration?: number
  expectedUserId?: string
}
export interface DocumentChartUiRequest extends DocumentChartUiTarget {
  commandId: DocumentChartUiCommandId
  unitId: string
  source: DocumentModel
  revision: number
  historyGeneration: number
  userId: string
  inputSession?: DocumentInputSession
  input: DocumentChartUiInput
  assertCurrent(): void
}
export interface DocumentChartUiEditor { execute(request: DocumentChartUiRequest): boolean }
/** Keep the same public UTF-16 stream coordinates as the insert operation. */
export function documentChartUiRangeAtSelection(source: DocumentModel, selection: DocumentSelection,
  index: DocumentPublicBodyIndex = documentPublicBodyIndex(source)): DocumentChartUiInsertRange | undefined {
  if (selection.tableSelection || !sameTarget(selection.anchor, selection.focus) || selection.anchor.offset !== selection.focus.offset) return undefined
  const segment = flattenDocumentBody(index.model).segments.find(segment => sameTarget(segment, selection.focus))
  if (!segment || !Number.isSafeInteger(selection.focus.offset) || selection.focus.offset < 0 || selection.focus.offset > segment.text.length) return undefined
  const offset = documentPublicOffsetAtFlat(index, segment.startOffset + selection.focus.offset)
  return { startOffset: offset, endOffset: offset, collapsed: true }
}
/** Public stream/resource addressing is resolved at the Facade boundary. */
export function resolveDocumentChartUiTarget(source: DocumentModel, kind: 'insert' | 'edit', input: {
  chartId?: string; drawingId?: string; insertRange?: DocumentChartUiInsertRange
}, session?: DocumentInputSession, legacy = false, bodyIndex?: DocumentPublicBodyIndex): DocumentChartUiTarget | undefined {
  if (kind === 'edit') {
    if (!input.chartId) return undefined
    const candidates = (source.charts ?? []).filter(chart =>
      (documentChartResourceIds(chart).chartId === input.chartId || legacy && chart.id === input.chartId)
      && (input.drawingId === undefined || chart.id === input.drawingId))
    if (candidates.length !== 1) return undefined
    const chart = candidates[0]!
    return { kind, chart, host: chart.placement.host && cloneModel(chart.placement.host) }
  }
  if (input.insertRange) {
    const range = input.insertRange
    if (!range.collapsed || range.startOffset !== range.endOffset || range.rangeType === 'RECT') return undefined
    if (!legacy && range.segmentId) return undefined
    const host = resolveDocumentSegmentHost(source, range.segmentId ?? ''),
      index = !host && bodyIndex?.model === source ? bodyIndex : documentPublicBodyIndex(source, host),
      selection = documentSelectionAtPublicBodyIndexRange(index, range.startOffset, range.endOffset)
    if (session?.valid && (session.location.kind !== DocInputKind.Body || !sameDocumentBlockHost(session.location.host, host))) return undefined
    if (!legacy) {
      const body = index.data.body, offset = range.startOffset
      if (body.tables?.some(table => table.startIndex <= offset && offset < table.endIndex)
        || body.blockRanges?.some(block => block.startIndex <= offset && offset <= block.endIndex)
        || body.customBlocks?.some(block => block.startIndex === offset)) return undefined
      if (!selection || selection.focus.row !== undefined || selection.focus.cellBlockId) {
        const boundary = index.structures.blocks.find(block => block.end === offset && block.container === source.blocks)
        if (boundary) return { kind, insertAfterBlockId: boundary.block.id }
      }
    }
    if (!selection || selection.tableSelection || !sameTarget(selection.anchor, selection.focus)
      || selection.anchor.offset !== selection.focus.offset) return undefined
    if (!legacy && (host || selection.focus.row !== undefined || selection.focus.cellBlockId)) return undefined
    // The body index precedes snapshot projection of chart and shape atoms into customBlocks.
    if (!legacy && index.data.body.dataStream[range.startOffset] === '\uFFFC') {
      let offset = 0
      for (const run of runsForTarget(source, selection.focus)) {
        if (offset === selection.focus.offset && (documentChartAtom(run) || documentShapeAtom(run))) return undefined
        offset += run.text.length
        if (offset > selection.focus.offset) break
      }
    }
    return { kind, host, selection }
  }
  if (session?.valid) {
    if (session.location.kind !== DocInputKind.Body) return undefined
    const { host, selection } = session.location
    if (selection.tableSelection || !sameTarget(selection.anchor, selection.focus)
      || selection.anchor.offset !== selection.focus.offset) return undefined
    if (!legacy && (host || selection.focus.row !== undefined || selection.focus.cellBlockId)) return undefined
    if (!legacy) {
      const index = bodyIndex?.model === source ? bodyIndex : documentPublicBodyIndex(source),
        insertRange = documentChartUiRangeAtSelection(source, selection, index)
      if (!insertRange) return undefined
      return resolveDocumentChartUiTarget(source, kind, { insertRange }, session, false, index)
    }
    return { kind, host: host && cloneModel(host), selection: cloneModel(selection) }
  }
  return { kind }
}
const editors = new WeakMap<OfficeStudio, Map<string, DocumentChartUiEditor>>()
export function bindDocumentChartUiEditor(api: OfficeStudio, unitId: string, editor: DocumentChartUiEditor): Disposable {
  const execute = editor?.execute
  if (typeof execute !== 'function') throw new TypeError('文档图表需要有效的界面宿主。')
  const units = editors.get(api) ?? new Map<string, DocumentChartUiEditor>(), owner = { execute: execute.bind(editor) }
  editors.set(api, units); units.set(unitId, owner)
  return { dispose() {
    if (units.get(unitId) === owner) units.delete(unitId)
    if (!units.size && editors.get(api) === units) editors.delete(api)
  } }
}
export function clearDocumentChartUiEditors(api: OfficeStudio, unitId?: string): void {
  if (unitId === undefined) editors.delete(api)
  else {
    const units = editors.get(api); units?.delete(unitId)
    if (!units?.size) editors.delete(api)
  }
}
export function isDocumentChartUiCommand(id: string): id is DocumentChartUiCommandId {
  return Object.values(DOCUMENT_CHART_UI_COMMANDS).some(command => command === id)
}
/** Validate descriptors before reading or spreading caller-controlled values. */
export function documentChartUiInput(raw: unknown): DocumentChartUiInput {
  try { assertDocumentWatermarkJson(raw ?? {}, true, 16 * 1024 * 1024) }
  catch (cause) { throw new TypeError('图表界面参数必须为有限、无环的普通数据，不能包含访问器或隐藏字段。', { cause }) }
  if (raw !== undefined && (!raw || typeof raw !== 'object' || Array.isArray(raw))) throw new TypeError('图表界面参数必须为普通对象。')
  const input = cloneModel(raw ?? {}) as DocumentChartUiInput,
    keys = ['unitId', 'chartId', 'drawingId', 'route', 'value', 'defaultChartType', 'defaultTableText', 'insertRange',
      'expectedRevision', 'expectedHistoryGeneration', 'inputGeneration', 'expectedUserId']
  if (Object.keys(input).some(key => !keys.includes(key))) throw new TypeError('图表界面命令包含未知参数。')
  for (const key of ['unitId', 'chartId', 'drawingId', 'expectedUserId'] as const) {
    if (input[key] !== undefined && (typeof input[key] !== 'string' || !input[key]!.trim())) throw new TypeError(`图表界面 ${key} 参数无效。`)
  }
  for (const key of ['expectedRevision', 'expectedHistoryGeneration', 'inputGeneration'] as const) {
    if (input[key] !== undefined && (!Number.isSafeInteger(input[key]) || input[key]! < 0)) throw new TypeError(`图表界面 ${key} 参数无效。`)
  }
  for (const key of ['value', 'defaultChartType'] as const) if (input[key] !== undefined) documentChartTypeFromPublicValue(input[key])
  if (input.defaultTableText !== undefined && typeof input.defaultTableText !== 'string') throw new TypeError('图表默认数据必须为文字。')
  if (input.route !== undefined) input.route = normalizeChartEditPanelRoute(input.route)
  const range = input.insertRange
  if (range !== undefined) {
    if (!range || typeof range !== 'object' || Array.isArray(range)
      || Object.keys(range).some(key => !['startOffset', 'endOffset', 'collapsed', 'direction', 'segmentId', 'segmentPage', 'isActive', 'rangeType'].includes(key))
      || !Number.isSafeInteger(range.startOffset) || !Number.isSafeInteger(range.endOffset) || range.startOffset < 0 || range.endOffset < range.startOffset
      || typeof range.collapsed !== 'boolean' || range.direction !== undefined && !['none', 'forward', 'backward'].includes(range.direction)
      || range.segmentId !== undefined && typeof range.segmentId !== 'string'
      || range.segmentPage !== undefined && (!Number.isSafeInteger(range.segmentPage) || range.segmentPage < 0)
      || range.isActive !== undefined && typeof range.isActive !== 'boolean'
      || range.rangeType !== undefined && !['TEXT', 'RECT'].includes(range.rangeType)) throw new TypeError('图表插入范围无效。')
  }
  return input
}
export function documentChartUiCommandKind(id: DocumentChartUiCommandId, input: DocumentChartUiInput): 'insert' | 'edit' {
  const kind = id === DOCUMENT_CHART_UI_COMMANDS.edit || id === DOCUMENT_CHART_UI_COMMANDS.legacyEditor && input.chartId ? 'edit' : 'insert'
  if (kind === 'edit') {
    if (!input.chartId || input.value !== undefined || input.defaultChartType !== undefined || input.defaultTableText !== undefined || input.insertRange !== undefined) {
      throw new TypeError('编辑图表需要图表标识，不能同时指定插入参数。')
    }
  } else if (input.chartId !== undefined || input.drawingId !== undefined || input.route !== undefined) throw new TypeError('插入图表不能指定既有图表或编辑路由。')
  return kind
}
function captureChartUiTarget(api: OfficeStudio, id: string, raw: unknown) {
  if (!isDocumentChartUiCommand(id)) return undefined
  const facadeGuard = workbookCommandGuard(raw)
  facadeGuard?.()
  const input = documentChartUiInput(raw), kind = documentChartUiCommandKind(id, input), unitId = input.unitId ?? api.activeDocumentId,
    source = unitId && api.getDocumentModel(unitId)
  if (!source) return undefined
  const revision = api.getDocumentRevision(unitId), history = api.editor.history.units[unitId], historyGeneration = api.editor.history.captureSavepoint(unitId).generation,
    state = api.getDocumentInputState(unitId), session = state && cloneDocumentInputSession(state), userId = api.currentUserId,
    owner = editors.get(api)?.get(unitId), signature = workbookCommandParamsSignature(raw), activeId = api.activeDocumentId, activeKind = api.editor.state.activeKind,
    target = resolveDocumentChartUiTarget(source, kind, input, session, id === DOCUMENT_CHART_UI_COMMANDS.legacyEditor)
  if (target?.chart && input.route?.tab === 'style' && !chartEditPanelCapabilities(documentChartSettingsDraft(target.chart).config)
    .sections.has(input.route.section!)) throw new RangeError('当前图表类型没有指定的编辑分组。')
  if (input.expectedRevision !== undefined && input.expectedRevision !== revision
    || input.expectedHistoryGeneration !== undefined && input.expectedHistoryGeneration !== historyGeneration
    || input.expectedUserId !== undefined && input.expectedUserId !== userId
    || input.inputGeneration !== undefined && (!session?.valid || session.generation !== input.inputGeneration || session.modelRevision !== revision)) {
    throw new RangeError('图表界面的文档、用户、历史或输入位置已改变。')
  }
  const assertCurrent = () => {
    facadeGuard?.()
    documentChartUiInput(raw)
    const latest = api.getDocumentInputState(unitId)
    if (api.isDisposed || api.getDocumentModel(unitId) !== source || api.getDocumentRevision(unitId) !== revision
      || api.currentUserId !== userId || api.editor.history.units[unitId] !== history
      || api.editor.history.captureSavepoint(unitId).generation !== historyGeneration || editors.get(api)?.get(unitId) !== owner
      || api.activeDocumentId !== activeId || api.editor.state.activeKind !== activeKind || workbookCommandParamsSignature(raw) !== signature
      || (!session ? !!latest : !latest || session.valid !== latest.valid || session.generation !== latest.generation
        || session.modelRevision !== latest.modelRevision || !sameDocumentInputLocation(session.location, latest.location))) {
      throw new RangeError('图表界面的文档、参数、用户、历史、选区或界面宿主已改变。')
    }
  }
  return { unitId, input, kind, source, revision, historyGeneration, session, userId, owner, target, assertCurrent }
}
export function captureDocumentChartUiCommandTarget(api: OfficeStudio, id: string, raw: unknown):
  { unitId: string; assertCurrent(): void } | undefined { return captureChartUiTarget(api, id, raw) }
export function documentChartUiCommandAliases(id: DocumentChartUiCommandId, kind: 'insert' | 'edit'): readonly DocumentChartUiCommandId[] {
  return id === DOCUMENT_CHART_UI_COMMANDS.legacyEditor
    ? [kind === 'insert' ? DOCUMENT_CHART_UI_COMMANDS.insert : DOCUMENT_CHART_UI_COMMANDS.edit]
    : [DOCUMENT_CHART_UI_COMMANDS.legacyEditor]
}
/** The UI operation opens a draft; existing chart commands own all mutations. */
export function registerDocumentChartUiCommands(api: OfficeStudio): Disposable {
  const owners = Object.values(DOCUMENT_CHART_UI_COMMANDS).map(id => api.registerCommand<unknown, boolean>(id, raw => {
    const current = captureChartUiTarget(api, id, raw)
    if (!current?.owner || !current.target || api.activeDocumentId !== current.unitId || api.editor.state.activeKind !== 'document') return false
    if (documentChartUiCommandAliases(id, current.kind).some(alias => api.getCommandDisabledReasons(alias, current.unitId).length)) return false
    current.assertCurrent(); api.assertContentReadAllowed(current.unitId)
    const scoped = current.target.host ? documentModelForBlockHost(current.source, current.target.host) : current.source,
      permission = { documentId: current.unitId, userId: current.userId }
    if (current.target.chart) assertDocumentChartEditable(scoped, current.target.chart.id, permission)
    else if (current.target.insertAfterBlockId) assertDocumentChartInsertAfterBlock(scoped, current.target.insertAfterBlockId, permission)
    else {
      const selection = current.target.selection, targets = selection ? permissionTargetsForSelection(scoped, selection) : []
      if (selection) assertDocumentTextSelectionEditable(scoped, selection)
      for (const action of ['view', 'edit'] as const) assertDocumentPermission(scoped.permissionRules ?? [], permission, action, targets)
    }
    current.assertCurrent()
    const request: DocumentChartUiRequest = { ...current.target, commandId: id, unitId: current.unitId, source: current.source,
      revision: current.revision, historyGeneration: current.historyGeneration, userId: current.userId,
      inputSession: current.session && cloneDocumentInputSession(current.session), input: cloneModel(current.input), assertCurrent: current.assertCurrent }
    const result = current.owner.execute(request)
    if (typeof result !== 'boolean') throw new TypeError('文档图表界面宿主必须同步返回布尔结果。')
    return result
  }))
  return { dispose() { for (const owner of owners) owner.dispose() } }
}
