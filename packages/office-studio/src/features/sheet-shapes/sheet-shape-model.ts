import type { SheetDrawingShapeDTO } from '../../domain/sheet-drawings.ts'
import type { ShapeRenderInput, SheetShapeData, SheetShapePresetGeometry, SheetShapeText } from '../../domain/sheet-shapes.ts'
import { normalizeDrawingAffineGeometry } from '../../domain/drawing-affine.ts'
import { normalizeSheetImageResource } from '../sheet-images/sheet-image-model.ts'
import { normalizeSheetShapeTextWarp } from './sheet-shape-text-warp-model.ts'
import { assertDrawingMLEffectGraph, assertDrawingMLBitmapEffects } from './drawingml-effect-model.ts'

export const SHEET_SHAPE_MAX_BYTES = 32 * 1024 * 1024
export const SHEET_SHAPE_MAX_OBJECTS = 10000
export class SheetShapeError extends Error {
  readonly code: string;
  constructor(code: string, message: string) { super(`${code}: ${message}`);
    this.code = code;
     this.name = 'SheetShapeError' }
}
function fail(message = '形状数据无效。'): never { throw new SheetShapeError('SHEET_SHAPE_INVALID', message) }
type RecordValue = Record<string, unknown>
export function assertSheetShapeJson(value: unknown): void {
  let nodes = 0, bytes = 0; const active = new Set<object>()
  const account = (amount: number) => { bytes += amount; if (bytes > SHEET_SHAPE_MAX_BYTES) throw new SheetShapeError('SHEET_SHAPE_LIMIT', '形状JSON超过32MiB。') }
  const visit = (entry: unknown, depth: number) => {
    if (++nodes > 500000 || depth > 64) throw new SheetShapeError('SHEET_SHAPE_LIMIT', '形状结构超过预算。')
    if (typeof entry === 'string') { account(entry.length * 2); for (const char of entry) { const code = char.codePointAt(0)!; if (code >= 0xd800 && code <= 0xdfff) fail('形状文字含无效UTF-16。') }; return }
    if (entry === null || typeof entry === 'boolean' || typeof entry === 'number' && Number.isFinite(entry)) { account(16); return }
    if (!entry || typeof entry !== 'object' || active.has(entry)) fail('形状必须是有限、无环JSON。')
    if (Object.getOwnPropertySymbols(entry).length) fail('形状数据不接受Symbol键。')
    const fields = Object.getOwnPropertyDescriptors(entry)
    if (Array.isArray(entry)) {
      if (Object.keys(entry).length !== entry.length || Object.keys(entry).some(key => !/^(?:0|[1-9]\d*)$/.test(key))) fail('形状数组含空洞或扩展属性。')
    } else if (![Object.prototype, null].includes(Object.getPrototypeOf(entry))) fail('形状数据只接受普通对象。')
    for (const [key, field] of Object.entries(fields)) {
      if (Array.isArray(entry) && key === 'length') continue
      if (!field.enumerable || !('value' in field)) fail('形状数据不能包含getter或隐藏属性。')
    }
    active.add(entry)
    for (const [key, field] of Object.entries(fields)) if (!(Array.isArray(entry) && key === 'length')) { visit(key, depth + 1); visit(field.value, depth + 1) }
    active.delete(entry)
  }
  visit(value, 0)
  if (bytes > SHEET_SHAPE_MAX_BYTES || new TextEncoder().encode(JSON.stringify(value)).byteLength > SHEET_SHAPE_MAX_BYTES) throw new SheetShapeError('SHEET_SHAPE_LIMIT', '形状JSON超过32MiB。')
}
function object(value: unknown, keys?: readonly string[]): asserts value is RecordValue { if (!value || typeof value !== 'object' || Array.isArray(value) || keys && Object.keys(value).some(key => !keys.includes(key))) fail() }
function array(value: unknown, max = 10000): asserts value is unknown[] { if (!Array.isArray(value) || value.length > max) fail('形状数组超过有效数量。') }
function number(value: unknown, min = -1e9, max = 1e9): asserts value is number { if (typeof value !== 'number' || !Number.isFinite(value) || value < min || value > max) fail('形状数值超出有效范围。') }
function integer(value: unknown, min: number, max: number): asserts value is number { number(value, min, max); if (!Number.isSafeInteger(value)) fail() }
function text(value: unknown, max = 1000000): asserts value is string { if (typeof value !== 'string' || value.length > max) fail('形状文字过长或类型错误。') }
function id(value: unknown): asserts value is string { text(value, 1024); if (!value.trim()) fail('形状ID为空。') }
function boolean(value: unknown): void { if (typeof value !== 'boolean') fail() }
function member(value: unknown, values: readonly unknown[]): void { if (!values.includes(value)) fail('未知形状选项。') }
function optional(value: RecordValue, keys: readonly string[], validate: (entry: unknown) => void): void { for (const key of keys) if (value[key] !== undefined) validate(value[key]) }
function point(value: unknown): void { object(value, ['x', 'y']); number(value.x); number(value.y) }
const guideOperations = new Set(['val', '+-', '*/', '+/', '?:', 'abs', 'min', 'max', 'sqrt', 'mod', 'sin', 'cos', 'tan', 'at2', 'cat2', 'sat2', 'pin'])
function guide(value: unknown): void { object(value, ['name', 'formula']); id(value.name); text(value.formula, 4096); if (!guideOperations.has(value.formula.trim().split(/\s+/)[0]!)) fail('未知几何guide运算。') }
function coordinate(value: unknown): void { if (typeof value === 'number') number(value); else { text(value, 128); if (!/^[A-Za-z_\d][A-Za-z_\d.-]*$/.test(value)) fail('几何坐标引用无效。') } }
export function assertSheetShapeGeometry(value: unknown): asserts value is SheetShapePresetGeometry {
  object(value, ['adjustments', 'guides', 'handles', 'connections', 'textRect', 'paths'])
  for (const field of ['adjustments', 'guides'] as const) { array(value[field], 10000); const names = new Set<string>(); for (const item of value[field]) { guide(item); const name = (item as { name: string }).name; if (names.has(name)) fail('几何guide重名。'); names.add(name) } }
  array(value.handles, 1024)
  for (const handle of value.handles) {
    object(handle, ['kind', 'x', 'y', 'xGuide', 'yGuide', 'radiusGuide', 'angleGuide', 'minX', 'maxX', 'minY', 'maxY', 'minRadius', 'maxRadius', 'minAngle', 'maxAngle'])
    member(handle.kind, ['xy', 'polar']); coordinate(handle.x); coordinate(handle.y)
    optional(handle, ['xGuide', 'yGuide', 'radiusGuide', 'angleGuide'], id); optional(handle, ['minX', 'maxX', 'minY', 'maxY', 'minRadius', 'maxRadius', 'minAngle', 'maxAngle'], coordinate)
  }
  array(value.connections, 1024); for (const connection of value.connections) { object(connection, ['x', 'y', 'angle']); coordinate(connection.x); coordinate(connection.y); coordinate(connection.angle) }
  object(value.textRect, ['left', 'top', 'right', 'bottom']); for (const item of Object.values(value.textRect)) coordinate(item)
  array(value.paths, 1024); let commands = 0
  for (const path of value.paths) {
    object(path, ['width', 'height', 'fill', 'stroke', 'extrusion', 'commands']); optional(path, ['width', 'height'], value => number(value, .000001)); optional(path, ['stroke', 'extrusion'], boolean)
    if (path.fill !== undefined) member(path.fill, ['none', 'norm', 'lighten', 'lightenLess', 'darken', 'darkenLess', 'evenodd'])
    array(path.commands, 100000); commands += path.commands.length
    for (const command of path.commands) {
      object(command, ['kind', 'values']); member(command.kind, ['move', 'line', 'cubic', 'quadratic', 'arc', 'close']); array(command.values, 6)
      const expected = { move: 2, line: 2, cubic: 6, quadratic: 4, arc: 4, close: 0 }[command.kind as string]
      if (command.values.length !== expected) fail('形状路径参数数量无效。')
      command.values.forEach(coordinate)
    }
  }
  if (!value.paths.length || commands > 100000) throw new SheetShapeError('SHEET_SHAPE_LIMIT', '形状路径为空或超过预算。')
}
function adjustments(value: unknown): void { object(value); if (Object.keys(value).length > 1024) fail(); for (const [name, entry] of Object.entries(value)) { id(name); number(entry, -2147483647, 2147483647) } }
function insets(value: unknown, bounded = false, partial = false): void { object(value, ['left', 'top', 'right', 'bottom']); for (const key of ['left', 'top', 'right', 'bottom']) if (!partial || value[key] !== undefined) number(value[key], bounded ? 0 : -1e6, 1e6) }
function fill(value: unknown): void {
  object(value, ['kind', 'color', 'opacity', 'gradient', 'pattern', 'picture']); member(value.kind, ['none', 'solid', 'gradient', 'pattern', 'picture']); optional(value, ['color'], entry => text(entry, 256)); optional(value, ['opacity'], entry => number(entry, 0, 1))
  if (value.kind === 'solid' && typeof value.color !== 'string') fail('纯色填充缺少颜色。')
  if (value.gradient !== undefined) {
    object(value.gradient, ['kind', 'angle', 'scaled', 'rotateWithShape', 'flip', 'tileRect', 'stops', 'path', 'focus']); member(value.gradient.kind, ['linear', 'radial', 'angular', 'diamond']); optional(value.gradient, ['angle'], number)
    optional(value.gradient, ['scaled', 'rotateWithShape'], boolean); if (value.gradient.flip !== undefined) member(value.gradient.flip, ['none', 'x', 'y', 'xy']); if (value.gradient.tileRect !== undefined) insets(value.gradient.tileRect)
    if (value.gradient.path !== undefined) member(value.gradient.path, ['circle', 'rect', 'shape']); if (value.gradient.focus !== undefined) insets(value.gradient.focus, false, true)
    array(value.gradient.stops, 256); if (value.gradient.stops.length < 2) fail('渐变至少需要两个色标。')
    for (const stop of value.gradient.stops) { object(stop, ['position', 'color', 'opacity']); number(stop.position, 0, 1); text(stop.color, 256); optional(stop, ['opacity'], entry => number(entry, 0, 1)) }
  } else if (value.kind === 'gradient') fail('渐变填充缺少渐变定义。')
  if (value.pattern !== undefined) { object(value.pattern, ['preset', 'foreground', 'background']); text(value.pattern.preset, 128); text(value.pattern.foreground, 256); text(value.pattern.background, 256) }
  else if (value.kind === 'pattern') fail('图案填充缺少图案定义。')
  if (value.picture !== undefined) {
    object(value.picture, ['resource', 'mode', 'crop', 'stretch', 'tile', 'rotateWithShape', 'effects']); normalizeSheetImageResource(value.picture.resource); member(value.picture.mode, ['stretch', 'tile'])
    optional(value.picture, ['crop', 'stretch'], entry => insets(entry)); optional(value.picture, ['rotateWithShape'], boolean)
    if (value.picture.tile !== undefined) { object(value.picture.tile, ['scaleX', 'scaleY', 'offsetX', 'offsetY', 'alignment', 'flip', 'dpi']); optional(value.picture.tile, ['scaleX', 'scaleY'], entry => number(entry, .000001, 1e6)); optional(value.picture.tile, ['offsetX', 'offsetY'], number); if (value.picture.tile.alignment !== undefined) member(value.picture.tile.alignment, ['tl', 't', 'tr', 'l', 'ctr', 'r', 'bl', 'b', 'br']); if (value.picture.tile.flip !== undefined) member(value.picture.tile.flip, ['none', 'x', 'y', 'xy']); optional(value.picture.tile, ['dpi'], entry => number(entry, 1, 100000)) }
    if (value.picture.effects !== undefined) assertDrawingMLBitmapEffects(value.picture.effects, fill)
  } else if (value.kind === 'picture') fail('图片填充缺少媒体。')
}
function arrow(value: unknown): void { object(value, ['kind', 'width', 'length']); member(value.kind, ['none', 'triangle', 'open', 'diamond', 'stealth', 'oval']); for (const field of ['width', 'length']) if (value[field] !== undefined) member(value[field], ['small', 'medium', 'large']) }
function shapeText(value: unknown): void {
  object(value, ['text', 'runs', 'document', 'geometry', 'fontFamily', 'fontSize', 'bold', 'italic', 'underline', 'strike', 'color', 'fill', 'stroke', 'align', 'verticalAlign', 'direction', 'wrap', 'autoFit', 'overflow', 'fontScale', 'lineSpaceReduction', 'padding', 'effects', 'warp'])
  if (value.geometry !== undefined) normalizeDrawingAffineGeometry(value.geometry)
  text(value.text); optional(value, ['fontFamily', 'color'], entry => text(entry, 1024)); optional(value, ['fontSize'], entry => number(entry, .1, 4096)); optional(value, ['bold', 'italic', 'underline', 'strike', 'wrap'], boolean)
  if (value.fill !== undefined) fill(value.fill)
  if (value.stroke !== undefined) shapeStroke(value.stroke)
  if (value.align !== undefined) member(value.align, ['left', 'center', 'right', 'justify', 'distributed'])
  if (value.verticalAlign !== undefined) member(value.verticalAlign, ['top', 'middle', 'bottom'])
  if (value.direction !== undefined) member(value.direction, ['horizontal', 'vertical', 'vertical270', 'stacked', 'eastAsianVertical', 'mongolianVertical', 'wordArtVerticalRtl'])
  if (value.autoFit !== undefined) member(value.autoFit, ['none', 'shrink', 'resize']); if (value.overflow !== undefined) member(value.overflow, ['overflow', 'clip', 'ellipsis'])
  optional(value, ['fontScale', 'lineSpaceReduction'], entry => number(entry, 0, 100000)); if (value.padding !== undefined) insets(value.padding, true)
  if (value.document !== undefined) { object(value.document); if (value.document.kind !== 'document' || !Array.isArray(value.document.blocks)) fail('形状富文本缺少文档模型。') }
  if (value.runs !== undefined) {
    array(value.runs, 100000); let content = ''
    for (const run of value.runs) {
      object(run, ['text', 'fontFamily', 'fontSize', 'bold', 'italic', 'underline', 'strike', 'color', 'hyperlink', 'fill', 'stroke'])
      text(run.text)
      content += run.text
      optional(run, ['fontFamily', 'color', 'hyperlink'], entry => text(entry, 4096))
      optional(run, ['fontSize'], entry => number(entry, .1, 4096))
      optional(run, ['bold', 'italic', 'underline', 'strike'], boolean)
      if (run.fill !== undefined) fill(run.fill)
      if (run.stroke !== undefined) shapeStroke(run.stroke)
    }
    if (content !== value.text) fail('形状富文本运行与文本摘要不一致。')
  }
  if (value.effects !== undefined) effects(value.effects)
  if (value.warp !== undefined) normalizeSheetShapeTextWarp(value.warp)
}
function effects(value: unknown): void {
  object(value, ['shadow', 'glow', 'softEdge', 'reflection', 'scene3d', 'shape3d', 'graph', 'list']); optional(value, ['softEdge'], entry => number(entry, 0, 10000))
  if (value.graph !== undefined) assertDrawingMLEffectGraph(value.graph, fill)
  if (value.list !== undefined) { array(value.list, 2); for (const node of value.list) { object(node); if (!['blur', 'fillOverlay'].includes(String(node.kind))) fail('effectLst 附加效果必须是 blur 或 fillOverlay。') }; assertDrawingMLEffectGraph({ kind: 'cont', attributes: { type: 'tree' }, children: value.list }, fill) }
  if (value.shadow !== undefined) { object(value.shadow, ['kind', 'preset', 'color', 'opacity', 'blur', 'distance', 'angle', 'scaleX', 'scaleY', 'skewX', 'skewY', 'rotateWithShape', 'alignment']); text(value.shadow.color, 256); optional(value.shadow, ['preset'], entry => text(entry, 256)); for (const key of ['opacity', 'blur', 'distance', 'angle']) number(value.shadow[key], key === 'angle' ? -1e9 : 0, key === 'opacity' ? 1 : 1e9); optional(value.shadow, ['scaleX', 'scaleY', 'skewX', 'skewY'], number); optional(value.shadow, ['rotateWithShape'], boolean); if (value.shadow.alignment !== undefined) member(value.shadow.alignment, ['tl', 't', 'tr', 'l', 'ctr', 'r', 'bl', 'b', 'br']); if (value.shadow.kind !== undefined) member(value.shadow.kind, ['outer', 'inner', 'preset']) }
  if (value.shadow !== undefined) { object(value.shadow); if (value.shadow.kind === 'preset' && (typeof value.shadow.preset !== 'string' || !/^shdw(?:[1-9]|1\d|20)$/.test(value.shadow.preset))) fail('未知 DrawingML 预设阴影。') }
  if (value.glow !== undefined) { object(value.glow, ['color', 'opacity', 'radius']); text(value.glow.color, 256); number(value.glow.opacity, 0, 1); number(value.glow.radius, 0, 10000) }
  if (value.reflection !== undefined) { object(value.reflection, ['blur', 'startAlpha', 'endAlpha', 'startPosition', 'endPosition', 'distance', 'direction', 'fadeDirection', 'scaleX', 'scaleY', 'skewX', 'skewY', 'rotateWithShape', 'alignment']); optional(value.reflection, ['startAlpha', 'endAlpha', 'startPosition', 'endPosition'], entry => number(entry, 0, 1)); optional(value.reflection, ['blur', 'distance', 'direction', 'fadeDirection', 'scaleX', 'scaleY', 'skewX', 'skewY'], number); optional(value.reflection, ['rotateWithShape'], boolean); if (value.reflection.alignment !== undefined) member(value.reflection.alignment, ['tl', 't', 'tr', 'l', 'ctr', 'r', 'bl', 'b', 'br']) }
  // Camera/material are versioned named DrawingML records. They remain JSON
  // author instructions, never executable engine objects or DOM handles.
  if (value.scene3d !== undefined) {
    object(value.scene3d, ['camera', 'light', 'backdrop']); object(value.scene3d.camera, ['preset', 'fieldOfView', 'zoom', 'rotation']); id(value.scene3d.camera.preset); optional(value.scene3d.camera, ['fieldOfView', 'zoom'], number)
    object(value.scene3d.light, ['preset', 'direction', 'rotation']); id(value.scene3d.light.preset); id(value.scene3d.light.direction)
    const rotation = (value: unknown) => { object(value, ['latitude', 'longitude', 'revolution']); optional(value, ['latitude', 'longitude', 'revolution'], number) }
    optional(value.scene3d.camera, ['rotation'], rotation); optional(value.scene3d.light, ['rotation'], rotation)
    if (value.scene3d.backdrop !== undefined) { object(value.scene3d.backdrop, ['anchor', 'normal', 'up']); for (const key of ['anchor', 'normal', 'up']) { const vector = value.scene3d.backdrop[key]; object(vector, ['x', 'y', 'z']); number(vector.x); number(vector.y); number(vector.z) } }
  }
  if (value.shape3d !== undefined) { object(value.shape3d, ['z', 'depth', 'contourWidth', 'material', 'extrusionColor', 'contourColor', 'topBevel', 'bottomBevel']); optional(value.shape3d, ['z', 'depth', 'contourWidth'], number); optional(value.shape3d, ['material', 'extrusionColor', 'contourColor'], entry => text(entry, 256)); for (const key of ['topBevel', 'bottomBevel']) if (value.shape3d[key] !== undefined) { const bevel = value.shape3d[key]; object(bevel, ['preset', 'width', 'height']); optional(bevel, ['preset'], id); optional(bevel, ['width', 'height'], entry => number(entry, 0)) } }
}
function smartArt(value: unknown): void {
  object(value, ['version', 'viewport', 'layout', 'direction', 'rootNodeIds', 'nodes', 'presentationOrder', 'presentationShapes', 'quickStyleId', 'colorStyleId', 'structureDirty', 'topology', 'definitions'])
  if (value.version !== 1) fail('未知SmartArt版本。'); object(value.viewport, ['width', 'height']); number(value.viewport.width, .000001); number(value.viewport.height, .000001)
  object(value.layout, ['id', 'category', 'maxDepth', 'supportsAssistant', 'supportsAddAfter']); id(value.layout.id); id(value.layout.category); optional(value.layout, ['maxDepth'], entry => integer(entry, 1, 10000)); optional(value.layout, ['supportsAssistant', 'supportsAddAfter'], boolean)
  member(value.direction, ['ltr', 'rtl']); optional(value, ['quickStyleId', 'colorStyleId'], id); optional(value, ['structureDirty'], boolean)
  object(value.nodes); object(value.presentationShapes); array(value.rootNodeIds); array(value.presentationOrder)
  const nodes = value.nodes, visited = new Set<string>(), visiting = new Set<string>(), order = value.rootNodeIds
  if (Object.keys(nodes).length > SHEET_SHAPE_MAX_OBJECTS || Object.keys(value.presentationShapes).length > SHEET_SHAPE_MAX_OBJECTS) fail('SmartArt节点超过预算。')
  for (const [key, node] of Object.entries(nodes)) {
    id(key); object(node, ['id', 'parentId', 'childIds', 'role', 'text', 'fontSizeMode', 'formatOverrides']); if (node.id !== key) fail('SmartArt节点ID不一致。'); optional(node, ['parentId'], id); array(node.childIds)
    member(node.role, ['node', 'assistant', 'transition', 'document']); shapeText(node.text); if (node.fontSizeMode !== undefined) member(node.fontSizeMode, ['automatic', 'manual'])
    if (node.formatOverrides !== undefined) { object(node.formatOverrides, ['color', 'family', 'alignment', 'wrap']); for (const field of Object.values(node.formatOverrides)) boolean(field) }
  }
  const walk = (key: unknown, parent?: string, depth = 0): void => {
    id(key); if (!Object.hasOwn(nodes, key)) fail('SmartArt逻辑树引用不存在的节点。'); const node = nodes[key]; if (!node || visiting.has(key) || visited.has(key) || depth > 64) fail('SmartArt逻辑树含悬空、环或重复节点。'); object(node)
    if (node.parentId !== parent) fail('SmartArt父子关系不一致。'); visiting.add(key)
    for (const child of node.childIds as unknown[]) walk(child, key, depth + 1)
    visiting.delete(key); visited.add(key)
  }
  for (const key of order) walk(key)
  if (visited.size !== Object.keys(nodes).length) fail('SmartArt包含未连接节点。')
  const seen = new Set<string>()
  for (const key of value.presentationOrder) { id(key); if (seen.has(key) || !Object.hasOwn(value.presentationShapes, key)) fail('SmartArt呈现顺序无效。'); seen.add(key) }
  if (seen.size !== Object.keys(value.presentationShapes).length) fail('SmartArt呈现顺序缺少对象。')
  for (const [key, shape] of Object.entries(value.presentationShapes)) {
    object(shape, ['id', 'name', 'role', 'dataNodeIds', 'source', 'geometry', 'textGeometry', 'data', 'sourceId', 'targetId', 'textBindings', 'presentationPointId', 'textSource', 'textBodyPadding', 'styleReference']); if (shape.id !== key) fail(); member(shape.role, ['node', 'connector', 'background', 'decoration', 'image', 'text']); array(shape.dataNodeIds)
    for (const nodeId of shape.dataNodeIds) if (typeof nodeId !== 'string' || !Object.hasOwn(nodes, nodeId)) fail('SmartArt呈现对象引用缺失节点。')
    object(shape.source, ['preset', 'adjustments', 'geometry']); id(shape.source.preset); if (shape.source.adjustments !== undefined) adjustments(shape.source.adjustments)
    if (shape.source.geometry !== undefined) { if (shape.source.preset !== 'none') fail('SmartArt自定义几何必须使用none预设。'); assertSheetShapeGeometry(shape.source.geometry) }
    const frame = (value: unknown, flips = true) => { object(value, flips ? ['left', 'top', 'width', 'height', 'rotation', 'flipX', 'flipY', 'matrix'] : ['left', 'top', 'width', 'height', 'rotation', 'matrix']); number(value.left); number(value.top); number(value.width, .000001); number(value.height, .000001); optional(value, ['rotation'], number); if (flips) optional(value, ['flipX', 'flipY'], boolean); if (value.matrix !== undefined) normalizeDrawingAffineGeometry({ width: value.width, height: value.height, matrix: value.matrix }) }
    frame(shape.geometry); if (shape.textGeometry !== undefined) frame(shape.textGeometry, false)
    optional(shape, ['name', 'sourceId', 'targetId'], id)
    optional(shape, ['presentationPointId'], id); if (shape.textSource !== undefined) member(shape.textSource, ['dataNode', 'presentation']); if (shape.textBodyPadding !== undefined) insets(shape.textBodyPadding, true); optional(shape, ['styleReference'], smartArtInstruction)
    for (const field of ['sourceId', 'targetId']) if (shape[field] !== undefined && !Object.hasOwn(value.presentationShapes, shape[field] as string)) fail('SmartArt连接器引用不存在的呈现对象。')
    if (shape.textBindings !== undefined) { array(shape.textBindings, 10000); for (const binding of shape.textBindings) { object(binding, ['nodeId', 'paragraphIndex']); id(binding.nodeId); if (!Object.hasOwn(nodes, binding.nodeId)) fail('SmartArt文字绑定引用不存在的节点。'); integer(binding.paragraphIndex, 0, 1000000) } }
    shapeData(shape.data, false)
  }
  if (value.topology !== undefined) {
    const topology = value.topology; object(topology, ['pointOrder', 'points', 'connectionOrder', 'connections']); object(topology.points); object(topology.connections)
    const orderedKeys = (order: unknown, records: RecordValue) => { array(order); const keys = new Set<string>(); for (const key of order) { id(key); if (keys.has(key) || !Object.hasOwn(records, key)) fail('SmartArt拓扑顺序无效。'); keys.add(key) }; if (keys.size !== Object.keys(records).length) fail('SmartArt拓扑顺序缺少记录。') }
    orderedKeys(topology.pointOrder, topology.points); orderedKeys(topology.connectionOrder, topology.connections)
    const strings = (value: unknown) => { object(value); for (const [key, entry] of Object.entries(value)) { id(key); text(entry, 32768) } }
    for (const [key, point] of Object.entries(topology.points)) {
      object(point, ['id', 'kind', 'properties', 'text', 'program', 'connectionId', 'layoutVariableOrder', 'layoutVariables', 'formatOverrides', 'data']); if (point.id !== key) fail('SmartArt拓扑点ID不一致。'); id(point.kind); strings(point.properties); optional(point, ['text'], shapeText); optional(point, ['program'], smartArtInstruction); optional(point, ['connectionId'], id)
      if (point.layoutVariables !== undefined) { object(point.layoutVariables); for (const [name, record] of Object.entries(point.layoutVariables)) { id(name); strings(record) } }
      if (point.layoutVariableOrder !== undefined) { array(point.layoutVariableOrder); for (const name of point.layoutVariableOrder) { id(name); if (!point.layoutVariables || !Object.hasOwn(point.layoutVariables, name)) fail('SmartArt布局变量顺序无效。') } }
      if (point.formatOverrides !== undefined) { object(point.formatOverrides, ['color', 'family', 'alignment', 'wrap']); for (const value of Object.values(point.formatOverrides)) boolean(value) }
      if (point.data !== undefined) shapeData(point.data, false)
    }
    for (const [key, connection] of Object.entries(topology.connections)) { object(connection, ['id', 'kind', 'sourceId', 'targetId', 'sourceOrder', 'targetOrder', 'properties', 'presentationId']); if (connection.id !== key) fail('SmartArt拓扑关系ID不一致。'); id(connection.sourceId); id(connection.targetId); if (!Object.hasOwn(topology.points, connection.sourceId) || !Object.hasOwn(topology.points, connection.targetId)) fail('SmartArt拓扑关系包含悬空端点。'); integer(connection.sourceOrder, 0, 1000000); integer(connection.targetOrder, 0, 1000000); optional(connection, ['kind', 'presentationId'], id); optional(connection, ['properties'], strings) }
  }
  if (value.definitions !== undefined) { object(value.definitions, ['layout', 'quickStyle', 'colorStyle']); optional(value.definitions, ['layout', 'quickStyle', 'colorStyle'], smartArtInstruction) }
}
function smartArtInstruction(value: unknown): void {
  object(value, ['operation', 'scope', 'parameters', 'attributes', 'text', 'children']); id(value.operation); id(value.scope); const attributes = value.attributes; object(attributes)
  for (const [key, entry] of Object.entries(attributes)) { id(key); text(entry, 32768) }
  if (value.parameters !== undefined) {
    array(value.parameters, 10000)
    const projection = new Map<string, string>()
    for (const parameter of value.parameters) { object(parameter, ['name', 'scope', 'value']); id(parameter.name); optional(parameter, ['scope'], id); text(parameter.value, 32768); projection.set(parameter.name, parameter.value) }
    if (projection.size !== Object.keys(attributes).length || [...projection].some(([key, entry]) => attributes[key] !== entry)) fail('SmartArt有序参数与派生attributes不一致。')
  }
  optional(value, ['text'], text); array(value.children, 10000); value.children.forEach(smartArtInstruction)
}
function shapeStroke(value: unknown): void {
  object(value, ['fill', 'width', 'dash', 'join', 'cap', 'startArrow', 'endArrow'])
  fill(value.fill); number(value.width, 0, 10000)
  if (value.dash !== undefined) member(value.dash, ['solid', 'roundDot', 'squareDot', 'dash', 'dashDot', 'longDash', 'longDashDot', 'longDashDotDot', 'systemDash', 'systemDashDot', 'systemDashDotDot'])
  if (value.join !== undefined) member(value.join, ['miter', 'round', 'bevel'])
  if (value.cap !== undefined) member(value.cap, ['flat', 'round', 'square'])
  optional(value, ['startArrow', 'endArrow'], arrow)
}

function shapeData(value: unknown, allowSmartArt = true): void {
  object(value, ['version', 'fill', 'stroke', 'pathStrokes', 'text', 'effects', 'connector', 'formulaBinding', 'smartArt', 'sketch', 'quickStyleId', 'isTextBox']); if (value.version !== 1) fail('未知形状数据版本。')
  if (value.fill !== undefined) fill(value.fill)
  if (value.stroke !== undefined) shapeStroke(value.stroke)
  if (value.pathStrokes !== undefined) {
    array(value.pathStrokes, 1024)
    value.pathStrokes.forEach(shapeStroke)
  }
  if (value.text !== undefined) shapeText(value.text); if (value.effects !== undefined) effects(value.effects)
  if (value.connector !== undefined) {
    object(value.connector, ['start', 'end', 'route', 'routing', 'startArrow', 'endArrow'])
    for (const key of ['start', 'end']) { const endpoint = value.connector[key]; object(endpoint, ['shapeId', 'connectionIndex', 'x', 'y']); number(endpoint.x); number(endpoint.y); optional(endpoint, ['shapeId'], id); optional(endpoint, ['connectionIndex'], entry => integer(entry, 0, 1023)); if ((endpoint.shapeId === undefined) !== (endpoint.connectionIndex === undefined)) fail('连接线端点缺少形状或连接点。') }
    if (value.connector.route !== undefined) { array(value.connector.route, 10000); value.connector.route.forEach(point) }
    if (value.connector.routing !== undefined) member(value.connector.routing, ['straight', 'orthogonal', 'curved']); optional(value.connector, ['startArrow', 'endArrow'], arrow)
  }
  if (value.formulaBinding !== undefined) { object(value.formulaBinding, ['formula', 'animationEnabled', 'numberFormat', 'lastValue', 'lastError']); text(value.formulaBinding.formula, 32768); if (!value.formulaBinding.formula.startsWith('=')) fail('形状公式必须以等号开头。'); optional(value.formulaBinding, ['animationEnabled'], boolean); optional(value.formulaBinding, ['numberFormat', 'lastError'], entry => text(entry, 4096)); const scalar = value.formulaBinding.lastValue; if (scalar !== undefined && scalar !== null && !['string', 'number', 'boolean'].includes(typeof scalar)) fail('形状公式缓存必须是标量。') }
  if (value.smartArt !== undefined) { if (!allowSmartArt) fail('SmartArt子对象不能嵌套另一个SmartArt。'); smartArt(value.smartArt) }
  if (value.sketch !== undefined) member(value.sketch, ['none', 'curved', 'freehand', 'handDrawn']); optional(value, ['quickStyleId'], id); optional(value, ['isTextBox'], boolean)
}
export function normalizeSheetShapeData(value: unknown): SheetShapeData { assertSheetShapeJson(value); shapeData(value); return JSON.parse(JSON.stringify(value)) as SheetShapeData }
/** Reusable renderer boundary, without a fabricated workbook/sheet identity. */
export function normalizeShapeRenderInput(value: unknown): ShapeRenderInput {
  assertSheetShapeJson(value); object(value); id(value.id)
  const geometry = normalizeDrawingAffineGeometry(value.geometry)
  object(value.source)
  if (value.source.kind === 'preset') { object(value.source, ['kind', 'preset', 'adjustments']); id(value.source.preset); if (value.source.adjustments !== undefined) adjustments(value.source.adjustments) }
  else if (value.source.kind === 'path') { object(value.source, ['kind', 'path', 'viewBox']); text(value.source.path); object(value.source.viewBox, ['left', 'top', 'width', 'height']); number(value.source.viewBox.left); number(value.source.viewBox.top); number(value.source.viewBox.width, .000001); number(value.source.viewBox.height, .000001) }
  else if (value.source.kind === 'custom') { object(value.source, ['kind', 'geometry', 'adjustments']); assertSheetShapeGeometry(value.source.geometry); if (value.source.adjustments !== undefined) adjustments(value.source.adjustments) }
  else fail('未知形状来源。')
  optional(value, ['name', 'description'], entry => text(entry, 16384)); optional(value, ['visible', 'selectable'], boolean)
  if (value.metadata !== undefined) object(value.metadata)
  if (value.shapeData !== undefined) shapeData(value.shapeData)
  return JSON.parse(JSON.stringify({ id: value.id, source: value.source, geometry, ...Object.fromEntries(['name', 'description', 'visible', 'selectable', 'shapeData', 'metadata'].filter(key => value[key] !== undefined).map(key => [key, value[key]])) })) as ShapeRenderInput
}
function legacyData(value: RecordValue): SheetShapeData | undefined {
  if (value.style === undefined && value.text === undefined) return undefined
  const result: SheetShapeData = { version: 1 }, style = value.style && typeof value.style === 'object' ? value.style as RecordValue : {}
  const resolveColor = (value: unknown) => typeof value === 'string' ? value : value && typeof value === 'object' && 'color' in value && typeof value.color === 'string' ? value.color : undefined
  const color = resolveColor(style.fill ?? style.background), stroke = resolveColor(style.stroke ?? style.line ?? style.color)
  if (color) result.fill = color === 'none' ? { kind: 'none' } : { kind: 'solid', color, ...(typeof style.opacity === 'number' ? { opacity: style.opacity } : {}) }
  if (stroke) result.stroke = { fill: stroke === 'none' ? { kind: 'none' } : { kind: 'solid', color: stroke }, width: typeof style.strokeWidth === 'number' ? style.strokeWidth : 1 }
  if (value.text !== undefined) {
    object(value.text, ['content', 'style']); text(value.text.content); const legacy = value.text.style && typeof value.text.style === 'object' ? value.text.style as RecordValue : {}, textData: SheetShapeText = { text: value.text.content }
    for (const key of ['fontFamily', 'fontSize', 'bold', 'italic', 'underline', 'strike', 'color']) if (legacy[key] !== undefined) Object.assign(textData, { [key]: legacy[key] })
    result.text = textData
  }
  return result
}
export function normalizeSheetShape(value: unknown, expectedSheetId?: string): SheetDrawingShapeDTO {
  assertSheetShapeJson(value); object(value, ['id', 'sheetId', 'geometry', 'source', 'style', 'text', 'metadata', 'name', 'description', 'visible', 'selectable', 'placement', 'shapeData'])
  id(value.id); id(value.sheetId); if (expectedSheetId !== undefined && value.sheetId !== expectedSheetId) fail('形状与宿主工作表不一致。')
  const geometry = normalizeDrawingAffineGeometry(value.geometry)
  object(value.source); if (value.source.kind === 'preset') { object(value.source, ['kind', 'preset', 'adjustments']); id(value.source.preset); if (value.source.adjustments !== undefined) adjustments(value.source.adjustments) }
  else if (value.source.kind === 'path') { object(value.source, ['kind', 'path', 'viewBox']); text(value.source.path); object(value.source.viewBox, ['left', 'top', 'width', 'height']); number(value.source.viewBox.left); number(value.source.viewBox.top); number(value.source.viewBox.width, .000001); number(value.source.viewBox.height, .000001) }
  else if (value.source.kind === 'custom') { object(value.source, ['kind', 'geometry', 'adjustments']); assertSheetShapeGeometry(value.source.geometry); if (value.source.adjustments !== undefined) adjustments(value.source.adjustments) }
  else fail('未知形状来源。')
  optional(value, ['name', 'description'], entry => text(entry, 16384)); optional(value, ['visible', 'selectable'], boolean)
  if (value.metadata !== undefined) object(value.metadata)
  if (value.placement !== undefined) {
    object(value.placement); const p = value.placement
    if (p.kind === 'none') { object(p, ['kind', 'left', 'top', 'width', 'height']); number(p.left); number(p.top); number(p.width, .000001); number(p.height, .000001) }
    else if (p.kind === 'position' || p.kind === 'both') {
      object(p, p.kind === 'position' ? ['kind', 'from', 'width', 'height'] : ['kind', 'from', 'to'])
      for (const key of p.kind === 'position' ? ['from'] : ['from', 'to']) { const marker = p[key]; object(marker, ['row', 'column', 'rowOffset', 'columnOffset']); integer(marker.row, 0, 1048575); integer(marker.column, 0, 16383); number(marker.rowOffset, 0); number(marker.columnOffset, 0) }
      if (p.kind === 'position') { number(p.width, .000001); number(p.height, .000001) }
    } else fail('未知形状锚点类型。')
  }
  const data = value.shapeData ?? legacyData(value); if (data !== undefined) shapeData(data)
  const result = JSON.parse(JSON.stringify({ ...value, geometry, ...(data ? { shapeData: data } : {}) })) as SheetDrawingShapeDTO
  if (result.style !== undefined || result.text !== undefined) {
    result.metadata = { ...result.metadata, legacyAppearanceSource: { ...(result.style ? { style: result.style } : {}), ...(result.text ? { text: result.text } : {}) } }
    delete result.style; delete result.text
  }
  return result
}
export function normalizeSheetShapes(value: unknown, expectedSheetId: string): SheetDrawingShapeDTO[] {
  assertSheetShapeJson(value); array(value, SHEET_SHAPE_MAX_OBJECTS); const ids = new Set<string>()
  return value.map(entry => { const result = normalizeSheetShape(entry, expectedSheetId); if (ids.has(result.id)) fail('工作表形状ID重复。'); ids.add(result.id); return result })
}
