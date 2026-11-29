import type { SheetShapeData, SheetShapeText, SheetSmartArtData, SheetSmartArtNode, SheetSmartArtPresentationShape } from '../../domain/sheet-shapes.ts'
import type { SheetImageResource } from '../../domain/sheet-images.ts'
import { assertSheetShapeJson, normalizeSheetShapeData, SheetShapeError } from './sheet-shape-model.ts'
import { synchronizeSheetSmartArtTopology } from './sheet-smart-art-topology.ts'
import { applySheetSmartArtPresentationText, synchronizeSheetSmartArtPresentationText } from './sheet-smart-art-text.ts'
import { applySheetSmartArtMatchingCache, resolveSheetSmartArtLayoutId, sheetSmartArtCatalogEntry } from './sheet-smart-art-catalog.ts'
import { sheetSmartArtLayoutDefinition } from './sheet-smart-art-program.ts'
import { reflowSheetSmartArtProgram } from './sheet-smart-art-program-presentation.ts'
import { applySheetSmartArtColorStyle, applySheetSmartArtQuickStyle } from './sheet-smart-art-styles.ts'
import { editSheetShapeText, patchSheetShapeText } from './sheet-shape-text-edit.ts'
import { normalizeSheetImageResource } from '../sheet-images/sheet-image-model.ts'
import { reframeSheetSmartArtTextGeometry } from './sheet-smart-art-presentation.ts'
import type { SheetSmartArtTheme } from './sheet-smart-art-theme.ts'

export type SheetSmartArtPosition = 'before' | 'after' | 'above' | 'below' | 'assistant'
export interface SheetSmartArtInsert { node: SheetSmartArtNode; targetNodeId?: string; position: SheetSmartArtPosition }
export interface SheetSmartArtMove { nodeId: string; targetNodeId: string; position: Exclude<SheetSmartArtPosition, 'assistant'> }
export interface SheetSmartArtPresentationUpdate { data?: SheetSmartArtPresentationShape['data']; geometry?: SheetSmartArtPresentationShape['geometry']; source?: Partial<SheetSmartArtPresentationShape['source']> }
export type SheetSmartArtOperation =
  | { kind: 'batch'; operations: SheetSmartArtOperation[] }
  | { kind: 'replace'; data: SheetSmartArtData }
  | { kind: 'insert'; input: SheetSmartArtInsert } | { kind: 'delete' | 'promote' | 'demote'; nodeId: string }
  | { kind: 'move'; input: SheetSmartArtMove } | { kind: 'node'; nodeId: string; update: Partial<Pick<SheetSmartArtNode, 'text' | 'role' | 'fontSizeMode'>> }
  | { kind: 'direction'; direction: SheetSmartArtData['direction'] } | { kind: 'layout'; id: string; category: string }
  | { kind: 'quickStyle' | 'colorStyle'; id: string }
  | { kind: 'nodeText'; nodeId: string; text: string }
  | { kind: 'presentationText'; id: string; text: SheetShapeText; fontSizeChanged?: boolean; fontSizeNodeId?: string }
  | { kind: 'presentationImage'; id: string; resource: SheetImageResource }
  | { kind: 'presentation'; id: string; update: SheetSmartArtPresentationUpdate }
  | { kind: 'reset' }
const invalid = (message: string): never => { throw new SheetShapeError('SHEET_SHAPE_SMARTART', message) }
export function normalizeSheetSmartArt(data: SheetSmartArtData): SheetSmartArtData { return normalizeSheetShapeData({ version: 1, smartArt: data }).smartArt! }
function node(data: SheetSmartArtData, id: string): SheetSmartArtNode { if (!Object.hasOwn(data.nodes, id)) invalid('SmartArt节点不存在。'); return data.nodes[id]! }
function siblings(data: SheetSmartArtData, value: SheetSmartArtNode): string[] { return value.parentId ? node(data, value.parentId).childIds : data.rootNodeIds }
function descendants(data: SheetSmartArtData, id: string): string[] { const result = [id]; for (const child of node(data, id).childIds) result.push(...descendants(data, child)); return result }
function depth(data: SheetSmartArtData, id: string): number { let result = 1, current = node(data, id); while (current.parentId) { result++; current = node(data, current.parentId) }; return result }
function attach(data: SheetSmartArtData, value: SheetSmartArtNode, targetId: string | undefined, position: SheetSmartArtPosition): void {
  if (!targetId) { delete value.parentId; data.rootNodeIds.push(value.id); return }
  const target = node(data, targetId)
  if (position === 'below' || position === 'assistant') { value.parentId = target.id; target.childIds.push(value.id) }
  else if (position === 'above') {
    const list = siblings(data, target), index = list.indexOf(target.id); value.parentId = target.parentId; if (value.parentId === undefined) delete value.parentId
    list.splice(index, 1, value.id); value.childIds.push(target.id); target.parentId = value.id
  } else { const list = siblings(data, target); value.parentId = target.parentId; if (value.parentId === undefined) delete value.parentId; list.splice(list.indexOf(target.id) + (position === 'after' ? 1 : 0), 0, value.id) }
  if (position === 'assistant') { if (!data.layout.supportsAssistant) invalid('此SmartArt布局不接受助理分支。'); value.role = 'assistant' }
}
function validateDepth(data: SheetSmartArtData, before: SheetSmartArtData): void { if (data.layout.maxDepth && Object.keys(data.nodes).some(id => depth(data, id) > data.layout.maxDepth! && (!before.nodes[id] || depth(data, id) > depth(before, id)))) invalid('SmartArt节点超过此布局的层级上限。') }

/** Logical edits are independent of Canvas. A changed tree invalidates the
 * old presentation graph and is reflowed once by the host's layout service. */
export interface SheetSmartArtCalculationOptions { userId?: string; theme?: SheetSmartArtTheme }
export function applySheetSmartArtOperation(raw: SheetSmartArtData, operation: SheetSmartArtOperation,options:SheetSmartArtCalculationOptions={}): SheetSmartArtData {
  const userId=options.userId??'local-user'
  assertSheetShapeJson(operation)
  if (!['batch', 'replace', 'insert', 'delete', 'move', 'promote', 'demote', 'node', 'nodeText', 'direction', 'layout', 'quickStyle', 'colorStyle', 'presentation', 'presentationText', 'presentationImage', 'reset'].includes(operation.kind)) invalid('未知SmartArt编辑操作。')
  if (operation.kind === 'batch') { if (!Array.isArray(operation.operations) || !operation.operations.length || operation.operations.length > 10000) invalid('SmartArt批量编辑数量无效。'); return operation.operations.reduce((data, value) => applySheetSmartArtOperation(data, value,options), raw) }
  if (operation.kind === 'replace') return normalizeSheetSmartArt(operation.data)
  const data = normalizeSheetSmartArt(raw), before: SheetSmartArtData = JSON.parse(JSON.stringify(data)) as SheetSmartArtData
  if (operation.kind === 'insert') {
    const value = operation.input.node
    if (!['before', 'after', 'above', 'below', 'assistant'].includes(operation.input.position)) invalid('SmartArt插入位置无效。')
    if ((operation.input.position === 'before' || operation.input.position === 'after') && data.layout.supportsAddAfter === false) invalid('此SmartArt布局不接受新增同级节点。')
    if (Object.hasOwn(data.nodes, value.id) || value.childIds.length || value.parentId !== undefined) invalid('新增SmartArt节点必须有唯一ID且未连接到逻辑树。')
    Object.defineProperty(data.nodes, value.id, { value: JSON.parse(JSON.stringify(value)), enumerable: true, configurable: true, writable: true }); attach(data, data.nodes[value.id]!, operation.input.targetNodeId, operation.input.position); data.structureDirty = true
  } else if (operation.kind === 'delete') {
    const value = node(data, operation.nodeId), list = siblings(data, value), deleted = new Set(descendants(data, value.id)); list.splice(list.indexOf(value.id), 1)
    for (const id of deleted) delete data.nodes[id]
    for (const [id, shape] of Object.entries(data.presentationShapes)) if (shape.dataNodeIds.some(id => deleted.has(id))) {
      shape.dataNodeIds = shape.dataNodeIds.filter(id => !deleted.has(id))
      if (!shape.dataNodeIds.length) { delete data.presentationShapes[id]; data.presentationOrder = data.presentationOrder.filter(key => key !== id) }
    }
    for (const shape of Object.values(data.presentationShapes)) { if (shape.sourceId && !Object.hasOwn(data.presentationShapes, shape.sourceId)) delete shape.sourceId; if (shape.targetId && !Object.hasOwn(data.presentationShapes, shape.targetId)) delete shape.targetId; if (shape.textBindings) shape.textBindings = shape.textBindings.filter(binding => !deleted.has(binding.nodeId)) }
    data.structureDirty = true
  } else if (operation.kind === 'move') {
    if (!['before', 'after', 'above', 'below'].includes(operation.input.position)) invalid('SmartArt移动位置无效。')
    const value = node(data, operation.input.nodeId), target = node(data, operation.input.targetNodeId)
    if (descendants(data, value.id).includes(target.id)) invalid('SmartArt节点不能移动到自身或后代。')
    const list = siblings(data, value); list.splice(list.indexOf(value.id), 1); attach(data, value, target.id, operation.input.position); data.structureDirty = true
  } else if (operation.kind === 'promote') {
    const value = node(data, operation.nodeId)
    if (!value.parentId) return data
    const parent = node(data, value.parentId), list = siblings(data, value); list.splice(list.indexOf(value.id), 1); attach(data, value, parent.id, 'after'); data.structureDirty = true
  } else if (operation.kind === 'demote') {
    const value = node(data, operation.nodeId), list = siblings(data, value), index = list.indexOf(value.id)
    if (index <= 0) return data
    const previous = list[index - 1]!; list.splice(index, 1); attach(data, value, previous, 'below'); data.structureDirty = true
  } else if (operation.kind === 'node') {
    const value = node(data, operation.nodeId)
    if (operation.update.role === 'assistant' && !data.layout.supportsAssistant) invalid('此SmartArt布局不接受助理分支。')
    if (operation.update.role !== undefined && operation.update.role !== value.role || operation.update.fontSizeMode !== undefined && operation.update.fontSizeMode !== value.fontSizeMode) data.structureDirty = true
    if (operation.update.text) {
      const overrides = { ...value.formatOverrides }
      for (const [key, flag] of [['color', 'color'], ['fontFamily', 'family'], ['align', 'alignment'], ['wrap', 'wrap']] as const) if (operation.update.text[key] !== undefined && operation.update.text[key] !== value.text[key]) overrides[flag] = true
      if (Object.keys(overrides).length) value.formatOverrides = overrides
    }
    Object.assign(value, operation.update)
  }
  else if (operation.kind === 'nodeText') { const value = node(data, operation.nodeId); value.text = editSheetShapeText(value.text, operation.text,userId) }
  else if (operation.kind === 'direction') { data.direction = operation.direction; data.structureDirty = true }
  else if (operation.kind === 'layout') {
    const id = resolveSheetSmartArtLayoutId(operation.id), entry = sheetSmartArtCatalogEntry(id)!, definition = sheetSmartArtLayoutDefinition(id)!
    data.layout = { id, category: operation.category || entry.category, supportsAssistant: entry.supportsAssistant, ...(entry.maxDepth === undefined ? {} : { maxDepth: entry.maxDepth }), ...(entry.supportsAddAfter === undefined ? {} : { supportsAddAfter: entry.supportsAddAfter }) }
    data.definitions = { ...data.definitions, layout: definition }; data.structureDirty = true
  }
  else if (operation.kind === 'quickStyle') return normalizeSheetSmartArt(applySheetSmartArtQuickStyle(data, operation.id,userId))
  else if (operation.kind === 'colorStyle') return normalizeSheetSmartArt(applySheetSmartArtColorStyle(data, operation.id,userId))
  else if (operation.kind === 'presentation') {
    const shape = data.presentationShapes[operation.id]; if (!Object.hasOwn(data.presentationShapes, operation.id) || !shape) invalid('SmartArt呈现对象不存在。')
    const textGeometry = operation.update.geometry ? reframeSheetSmartArtTextGeometry(shape, operation.update.geometry) : undefined, { data: patch, source, ...update } = operation.update; Object.assign(shape, update)
    if (source) { const changedType = source.preset !== undefined && source.preset !== shape.source.preset; shape.source = {...shape.source,...source}; if(changedType&&!source.geometry)delete shape.source.geometry;if(changedType&&!source.adjustments)delete shape.source.adjustments }
    if (patch) { const originalText = shape.data.text; shape.data = { ...shape.data, ...patch }; if (patch.text && JSON.stringify(patch.text)!==JSON.stringify(originalText)) { shape.data.text=originalText??{text:''};applySheetSmartArtPresentationText(data, shape, patch.text,undefined,false,userId) } }
    if (textGeometry) shape.textGeometry = textGeometry
    if (operation.update.data?.connector) { const connector = operation.update.data.connector; if (connector.start.shapeId && data.presentationShapes[connector.start.shapeId]) shape.sourceId = connector.start.shapeId; else delete shape.sourceId; if (connector.end.shapeId && data.presentationShapes[connector.end.shapeId]) shape.targetId = connector.end.shapeId; else delete shape.targetId }
  }
  else if (operation.kind === 'presentationText') { const shape = data.presentationShapes[operation.id]; if (!shape) invalid('SmartArt呈现对象不存在。'); applySheetSmartArtPresentationText(data, shape, operation.text, operation.fontSizeNodeId, operation.fontSizeChanged,userId) }
  else if (operation.kind === 'presentationImage') { const shape = data.presentationShapes[operation.id]; if (!shape || shape.role !== 'image') invalid('SmartArt图片呈现对象不存在。'); shape.data.fill = { kind: 'picture', picture: { resource: normalizeSheetImageResource(operation.resource), mode: 'stretch', ...(shape.data.fill?.picture?.crop ? { crop: shape.data.fill.picture.crop } : {}) } } }
  else if (operation.kind === 'reset') {
    for (const value of Object.values(data.nodes)) { value.fontSizeMode = 'automatic'; delete value.formatOverrides; value.text = { text: value.text.text } }
    for (const shape of Object.values(data.presentationShapes)) shape.data = { version: 1 }
    delete data.quickStyleId; delete data.colorStyleId
    if (data.definitions) { delete data.definitions.quickStyle; delete data.definitions.colorStyle }
    data.structureDirty = true
    const reset = layoutSheetSmartArt(data, { ...options, ...data.viewport, preservePresentationStyles: false,userId })
    for(const shape of Object.values(reset.presentationShapes)){const picture=before.presentationShapes[shape.id]?.data.fill?.picture;if(shape.role==='image'&&picture)shape.data.fill={kind:'picture',picture:{resource:picture.resource,mode:'stretch'}}}
    for (const value of Object.values(reset.nodes)) {
      const original = before.nodes[value.id]!, rendered = reset.presentationOrder.map(id => reset.presentationShapes[id]!).find(shape => shape.data.text && shape.dataNodeIds.includes(value.id))?.data.text
      if (rendered) value.text = patchSheetShapeText(original.text, { color: rendered.color ?? '#FFFFFF', fontFamily: rendered.fontFamily ?? 'Arial', fontSize: rendered.fontSize ?? 14, bold: false, italic: false, underline: false, strike: false, align: rendered.align ?? 'center', wrap: rendered.wrap !== false },userId)
    }
    synchronizeSheetSmartArtPresentationText({ ...before, nodes: Object.fromEntries(Object.entries(before.nodes).map(([id, value]) => [id, { ...value, text: { text: value.text.text } }])) }, reset,userId)
    reset.topology = synchronizeSheetSmartArtTopology(before, reset)
    return normalizeSheetSmartArt(reset)
  }
  validateDepth(data, before)
  synchronizeSheetSmartArtPresentationText(before, data, userId, operation.kind === 'presentationText' || operation.kind==='presentation'&&operation.update.data?.text ? new Set([operation.id]) : undefined)
  if (data.structureDirty || JSON.stringify(data.nodes) !== JSON.stringify(before.nodes)) data.topology = synchronizeSheetSmartArtTopology(before, data)
  return normalizeSheetSmartArt(data)
}

export interface SheetSmartArtLayoutPlan extends SheetSmartArtCalculationOptions { width: number; height: number; gap?: number; preservePresentationStyles?: boolean }
function isPinnedProgram(data: SheetSmartArtData): boolean {
  const pinned = sheetSmartArtLayoutDefinition(data.layout.id), current = data.definitions?.layout
  const comparable = (value: NonNullable<typeof pinned>): unknown => [value.operation, value.attributes, value.children.map(comparable)]
  return !!pinned && (!current || JSON.stringify(comparable(pinned)) === JSON.stringify(comparable(current)))
}
/** Exact logical trees use their observable fixed caches. Other trees execute
 * the author DiagramML program; legacy authorless diagrams keep their own path. */
export function layoutSheetSmartArt(raw: SheetSmartArtData, options: SheetSmartArtLayoutPlan = raw.viewport): SheetSmartArtData {
  const data = normalizeSheetSmartArt(raw), width = options.width, height = options.height, gap = options.gap ?? 16
  if (![width, height, gap].every(value => Number.isFinite(value) && value > 0)) invalid('SmartArt布局尺寸无效。')
  data.viewport = { width, height }
  const preserveStyles = options.preservePresentationStyles !== false, cached = isPinnedProgram(data) ? applySheetSmartArtMatchingCache(data, preserveStyles, options.theme) : undefined, evaluated = cached ?? reflowSheetSmartArtProgram(data, preserveStyles,options.userId,options.theme)?.data
  if (evaluated) {
    let styled = evaluated
    if (data.colorStyleId&&!data.definitions?.colorStyle) styled = applySheetSmartArtColorStyle(styled, data.colorStyleId,options.userId)
    if (data.quickStyleId&&!data.definitions?.quickStyle) styled = applySheetSmartArtQuickStyle(styled, data.quickStyleId,options.userId)
    if (preserveStyles) for (const [id, shape] of Object.entries(styled.presentationShapes)) { const previous = data.presentationShapes[id]; if (previous) shape.data = { ...shape.data, ...previous.data, ...(shape.data.text ? { text: shape.data.text } : {}) } }
    return normalizeSheetSmartArt(styled)
  }
  const ordered: Array<{ value: SheetSmartArtNode; depth: number }> = [], visit = (id: string, depth: number) => { ordered.push({ value: node(data, id), depth }); for (const child of node(data, id).childIds) visit(child, depth + 1) }
  for (const id of data.rootNodeIds) visit(id, 0)
  const count = ordered.length, positions = new Map<string, SheetSmartArtPresentationShape['geometry']>(), category = data.layout.category
  if (!count) { data.presentationOrder = []; data.presentationShapes = {}; data.structureDirty = false; return data }
  const fit = (value: number) => Math.max(1, value)
  if (category === 'cycle' || category === 'relationship') {
    const nodeWidth = Math.min(width / 3, 140), nodeHeight = Math.min(height / 3, 70), radiusX = fit((width - nodeWidth - gap) / 2), radiusY = fit((height - nodeHeight - gap) / 2)
    ordered.forEach(({ value }, index) => { const angle = index * Math.PI * 2 / count - Math.PI / 2; positions.set(value.id, { left: width / 2 + Math.cos(angle) * radiusX - nodeWidth / 2, top: height / 2 + Math.sin(angle) * radiusY - nodeHeight / 2, width: nodeWidth, height: nodeHeight }) })
  } else if (category === 'hierarchy' || category === 'team') {
    const levels = new Map<number, SheetSmartArtNode[]>(); for (const item of ordered) levels.set(item.depth, [...levels.get(item.depth) ?? [], item.value])
    const nodeHeight = fit((height - gap * (levels.size - 1)) / levels.size)
    for (const [level, values] of levels) { const nodeWidth = fit((width - gap * (values.length - 1)) / values.length); values.forEach((value, index) => positions.set(value.id, { left: index * (nodeWidth + gap), top: level * (nodeHeight + gap), width: nodeWidth, height: nodeHeight })) }
  } else if (category === 'matrix' || category === 'picture') {
    const columns = Math.ceil(Math.sqrt(count)), rows = Math.ceil(count / columns), nodeWidth = fit((width - gap * (columns - 1)) / columns), nodeHeight = fit((height - gap * (rows - 1)) / rows)
    ordered.forEach(({ value }, index) => positions.set(value.id, { left: index % columns * (nodeWidth + gap), top: Math.floor(index / columns) * (nodeHeight + gap), width: nodeWidth, height: nodeHeight }))
  } else if (category === 'pyramid') {
    const nodeHeight = fit((height - gap * (count - 1)) / count)
    ordered.forEach(({ value }, index) => { const nodeWidth = width * (index + 1) / count; positions.set(value.id, { left: (width - nodeWidth) / 2, top: index * (nodeHeight + gap), width: nodeWidth, height: nodeHeight }) })
  } else {
    const horizontal = category === 'process' || category === 'timeline', nodeWidth = horizontal ? fit((width - gap * (count - 1)) / count) : width, nodeHeight = horizontal ? height : fit((height - gap * (count - 1)) / count)
    ordered.forEach(({ value, depth }, index) => positions.set(value.id, { left: horizontal ? index * (nodeWidth + gap) : depth * Math.min(16, width / 8), top: horizontal ? 0 : index * (nodeHeight + gap), width: horizontal ? nodeWidth : Math.max(1, nodeWidth - depth * Math.min(16, width / 8)), height: nodeHeight }))
  }
  const shapes: Record<string, SheetSmartArtPresentationShape> = {}, order: string[] = [], colors = ['#156082', '#0F9ED5', '#196B24', '#E97132', '#A02B93', '#0B3041']
  ordered.forEach(({ value }, index) => {
    const old = Object.values(data.presentationShapes).find(shape => shape.role === 'node' && shape.dataNodeIds.includes(value.id)), geometry = positions.get(value.id)!, id = old?.id ?? `node:${value.id}`,
      display = data.direction === 'rtl' ? { ...geometry, left: width - geometry.left - geometry.width } : geometry,
      shape: SheetSmartArtPresentationShape = { id, role: 'node', dataNodeIds: [value.id], source: old?.source ?? { preset: category === 'cycle' ? 'ellipse' : category === 'pyramid' ? 'trapezoid' : 'roundRect' }, geometry: display,
        data: { ...(old?.data ?? { version: 1, fill: { kind: 'solid', color: colors[index % colors.length] }, stroke: { fill: { kind: 'none' }, width: 0 } }), text: { ...value.text, text: value.text.text, color: value.text.color ?? '#FFFFFF', align: value.text.align ?? 'center', verticalAlign: value.text.verticalAlign ?? 'middle', autoFit: 'shrink' } } }
    Object.defineProperty(shapes, id, { value: shape, enumerable: true, writable: true, configurable: true }); order.push(id)
  })
  data.viewport = { width, height }; data.presentationOrder = order; data.presentationShapes = shapes; data.structureDirty = false
  return normalizeSheetSmartArt(data)
}
export function updateSheetSmartArtText(data: SheetSmartArtData, id: string, text: SheetShapeText): SheetSmartArtData {
  return applySheetSmartArtOperation(data, { kind: 'node', nodeId: id, update: { text } })
}
export function sheetSmartArtTextSummary(data: SheetSmartArtData): string { return data.rootNodeIds.flatMap(function walk(id): string[] { const value = node(data, id); return [value.text.text, ...value.childIds.flatMap(walk)] }).join('\n') }
export function smartArtShapeData(data: SheetSmartArtData): SheetShapeData { return { version: 1, smartArt: normalizeSheetSmartArt(data) } }
