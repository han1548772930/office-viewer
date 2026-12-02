import schema from '../../../../../schemas/drawingml-effects-v1.json'
import type { DrawingMLEffect, DrawingMLEffectGraph, DrawingMLEffectKind, DrawingMLEffectSource } from '../../domain/drawingml-effects.ts'
import type { SheetShapeFill } from '../../domain/sheet-shapes.ts'

export interface DrawingMLEffectField { kind: string; required?: boolean; min?: number; max?: number; unit?: string; default?: number | string | boolean; values?: string[] }
export interface DrawingMLEffectSpec { fields: Record<string, DrawingMLEffectField>; colors?: number[]; colorNames?: string[]; children?: string; fill?: boolean }
const operations: Record<string, DrawingMLEffectSpec> = schema.operations
export const DRAWINGML_EFFECT_MAX_NODES = 256
export const DRAWINGML_EFFECT_MAX_DEPTH = 24
const special = new Set<DrawingMLEffectSource>(['fill', 'line', 'fillLine', 'children'])
function fail(detail: string): never { throw new TypeError('DRAWINGML_EFFECT_INVALID: ' + detail) }
function object(value: unknown, keys?: string[]): asserts value is Record<string, unknown> {
  if (!value || typeof value !== 'object' || Array.isArray(value) || keys && Object.keys(value).some(key => !keys.includes(key))) fail('效果记录含未知字段。')
}
export function drawingMLEffectSpec(kind: DrawingMLEffectKind): DrawingMLEffectSpec { return operations[kind]! }
export function drawingMLEffectValue(node: DrawingMLEffect, field: string): string | number | boolean | undefined { return node.attributes[field] ?? operations[node.kind]?.fields[field]?.default }
export interface DrawingMLEffectPlanNode { effect?: DrawingMLEffect; source?: DrawingMLEffectSource | 'owner'; inputs: number[] }
export interface DrawingMLEffectPlan { nodes: DrawingMLEffectPlanNode[]; output: number; order: number[] }
/** A reference points at the named container's declared result. Its input is
 * the container's lexical parent, never the input at the reference site. */
export function compileDrawingMLEffectGraph(graph: DrawingMLEffectGraph): DrawingMLEffectPlan {
  const nodes: DrawingMLEffectPlanNode[] = [{ source: 'owner', inputs: [] }], names = new Map<string, number>(), refs: Array<{ id: number; name: string }> = []
  const sourceIds = new Map<DrawingMLEffectSource, number>()
  const compile = (node: DrawingMLEffect, input: number): number => {
    const id = nodes.length, record: DrawingMLEffectPlanNode = { effect: node, inputs: [] }; nodes.push(record)
    if (node.kind === 'cont') {
      if (typeof node.attributes.name === 'string') names.set(node.attributes.name, id)
      let previous = input; const siblings: number[] = []
      for (const child of node.children ?? []) { const result = compile(child, drawingMLEffectValue(node, 'type') === 'tree' ? previous : input); previous = result; siblings.push(result) }
      record.inputs = siblings.length ? drawingMLEffectValue(node, 'type') === 'tree' ? [previous] : siblings : [input]
    } else if (node.kind === 'effect') {
      const name = String(node.attributes.ref)
      if (special.has(name as DrawingMLEffectSource)) {
        const source = name as DrawingMLEffectSource; let sourceId = sourceIds.get(source)
        if (sourceId === undefined) { sourceId = nodes.length; nodes.push({ source, inputs: [] }); sourceIds.set(source, sourceId) }
        record.inputs = [sourceId]
      } else refs.push({ id, name })
    } else { record.inputs = [input]; for (const child of node.children ?? []) record.inputs.push(compile(child, input)) }
    return id
  }
  const output = compile(graph, 0)
  for (const ref of refs) { const id = names.get(ref.name); if (id === undefined) fail('效果引用不存在。'); nodes[ref.id]!.inputs = [id] }
  const checked = new Set<number>(), pending = new Set<number>(), order: number[] = []
  const visit = (id: number) => { if (pending.has(id)) fail('效果引用或顺序输入形成环。'); if (checked.has(id)) return; pending.add(id); for (const input of nodes[id]!.inputs) visit(input); pending.delete(id); checked.add(id); order.push(id) }
  // Unused named containers must also be valid; a later reference cannot turn
  // an already saved graph into a cycle or an unbounded hidden branch.
  for (let id = 0; id < nodes.length; id++) visit(id)
  const reachable = new Set<number>(); const retain = (id: number) => { if (reachable.has(id)) return; reachable.add(id); nodes[id]!.inputs.forEach(retain) }; retain(output)
  return { nodes, output, order: order.filter(id => reachable.has(id)) }
}
/** Validate names and expanded dependencies, including forward references.
 * Tree input dependencies are compiled by the renderer, then checked again. */
export function assertDrawingMLEffectGraph(value: unknown, fill: (value: unknown) => void): asserts value is DrawingMLEffectGraph {
  const names = new Map<string, DrawingMLEffect>(), active = new Set<object>(); let nodes = 0
  const visit = (value: unknown, depth: number): DrawingMLEffect => {
    if (++nodes > DRAWINGML_EFFECT_MAX_NODES || depth > DRAWINGML_EFFECT_MAX_DEPTH) fail('效果超过节点或深度预算。')
    object(value, ['kind', 'attributes', 'colors', 'fill', 'children'])
    if (active.has(value)) fail('效果含结构环。')
    const spec = typeof value.kind === 'string' ? operations[value.kind] : undefined
    if (!spec) fail('未知 DrawingML 效果。')
    object(value.attributes, Object.keys(spec.fields))
    for (const [key, rule] of Object.entries(spec.fields)) {
      const field = value.attributes[key]
      if (field === undefined) { if (rule.required) fail('效果缺少 ' + key); continue }
      if (rule.kind === 'number' && (typeof field !== 'number' || !Number.isFinite(field) || field < rule.min! || field > rule.max!)) fail('效果数值超过范围。')
      if (rule.kind === 'boolean' && typeof field !== 'boolean') fail('效果开关类型无效。')
      if (rule.kind === 'enum' && (typeof field !== 'string' || !rule.values?.includes(field))) fail('未知效果选项。')
      if (rule.kind === 'name' && (typeof field !== 'string' || !field.trim() || field.length > 1024 || /[\u0000-\u001f]/.test(field))) fail('效果名称无效。')
    }
    const colors = value.colors
    if (spec.colors) {
      if (colors === undefined && spec.colors[0]! > 0 || colors !== undefined && (!Array.isArray(colors) || colors.length < spec.colors[0]! || colors.length > spec.colors[1]!)) fail('效果颜色数量不匹配。')
      for (const color of Array.isArray(colors) ? colors : []) {
        object(color, ['color', 'opacity'])
        if (typeof color.color !== 'string' || color.color.length > 256 || typeof color.opacity !== 'number' || !Number.isFinite(color.opacity) || color.opacity < 0 || color.opacity > 1) fail('效果颜色无效。')
      }
    } else if (colors !== undefined) fail('效果不接受颜色。')
    if (spec.fill) { if (value.fill === undefined) fail('效果缺少填充。'); fill(value.fill) }
    else if (value.fill !== undefined) fail('效果不接受填充。')
    active.add(value)
    if (spec.children) {
      if (!Array.isArray(value.children) || spec.children === 'one' && (value.children.length !== 1 || value.children[0]?.kind !== 'cont')) fail('效果容器数量无效。')
      for (const child of value.children) visit(child, depth + 1)
    } else if (value.children !== undefined) fail('效果不接受子容器。')
    active.delete(value)
    const node = value as unknown as DrawingMLEffect, name = node.kind === 'cont' ? node.attributes.name : undefined
    if (typeof name === 'string') { if (names.has(name) || special.has(name as DrawingMLEffectSource)) fail('效果容器重名或覆盖保留来源。'); names.set(name, node) }
    return node
  }
  const root = visit(value, 0); if (root.kind !== 'cont') fail('效果图必须使用容器根。')
  const checked = new Set<DrawingMLEffect>(), pending = new Set<DrawingMLEffect>(); let expansions = 0
  const dependency = (node: DrawingMLEffect) => {
    if (pending.has(node)) fail('效果引用形成环。')
    if (checked.has(node)) return
    if (++expansions > 4096) fail('效果引用展开超过预算。')
    pending.add(node)
    if (node.kind === 'effect') {
      const ref = node.attributes.ref
      if (typeof ref !== 'string') fail('效果引用缺少名称。')
      if (!special.has(ref as DrawingMLEffectSource)) { const target = names.get(ref); if (!target) fail('效果引用不存在。'); dependency(target) }
    }
    for (const child of node.children ?? []) dependency(child)
    pending.delete(node); checked.add(node)
  }
  dependency(root); compileDrawingMLEffectGraph(root as DrawingMLEffectGraph)
}
export function drawingMLEffectFills(graph?: DrawingMLEffect): SheetShapeFill[] {
  if (!graph) return []
  return [...(graph.fill ? [graph.fill] : []), ...(graph.children ?? []).flatMap(drawingMLEffectFills)]
}
export function drawingMLEffectSources(graph?: DrawingMLEffect): Set<DrawingMLEffectSource> {
  const result = new Set<DrawingMLEffectSource>()
  const visit = (node: DrawingMLEffect) => { if (node.kind === 'effect' && special.has(node.attributes.ref as DrawingMLEffectSource)) result.add(node.attributes.ref as DrawingMLEffectSource); for (const child of node.children ?? []) visit(child) }
  if (graph) visit(graph)
  return result
}
export function assertDrawingMLBitmapEffects(value: unknown, fill: (value: unknown) => void): asserts value is DrawingMLEffectGraph {
  assertDrawingMLEffectGraph(value, fill)
  const allowed = new Set(['alphaBiLevel', 'alphaCeiling', 'alphaFloor', 'alphaInv', 'alphaMod', 'alphaModFix', 'alphaRepl', 'biLevel', 'blur', 'clrChange', 'clrRepl', 'duotone', 'fillOverlay', 'grayscl', 'hsl', 'lum', 'tint'])
  if (value.attributes.type !== 'tree' || value.attributes.name !== undefined || value.children.some(node => !allowed.has(node.kind))) fail('图片效果必须使用合法的有序 blip 列表。')
}
