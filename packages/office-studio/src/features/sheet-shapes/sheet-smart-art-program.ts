import type { SheetSmartArtData, SheetSmartArtInstruction } from '../../domain/sheet-shapes.ts'
import programs from './data/smart-art-programs.json'
import { SheetShapeError } from './sheet-shape-model.ts'

const programRows = programs.rows as Readonly<Record<string, readonly (readonly number[])[]>>, strings = programs.strings
/** Decode only standard DiagramML declarations. Evaluation below and in the
 * layout service is authored locally; the reference engine is never loaded. */
export function sheetSmartArtLayoutDefinition(id: string): SheetSmartArtInstruction | undefined {
  const rows = programRows[id]; if (!rows) return
  const result = rows.map(row => { const parameters = []; for (let index = 2; index < row.length; index += 2) parameters.push({ name: strings[row[index]!]!, value: strings[row[index + 1]!]! }); return { operation: strings[row[1]!]!, scope: 'diagram', parameters, attributes: Object.fromEntries(parameters.map(parameter => [parameter.name, parameter.value])), children: [] } as SheetSmartArtInstruction })
  rows.forEach((row, index) => { if (row[0]! >= 0) result[row[0]!]!.children.push(result[index]!) })
  return result[0]
}
export interface SmartArtProgramPoint { id: string; kind: 'doc' | 'node' | 'asst' | 'sibTrans' | 'parTrans'; parentId?: string; sourceId?: string; targetId?: string; childIds: string[]; order: number }
export interface SmartArtProgramScope { point: SmartArtProgramPoint; position: number; count: number; variables: Record<string, string> }
export interface SmartArtProgramBox {
  name: string; point: SmartArtProgramPoint; nodeIds: string[]; algorithm: { type: string; parameters: Record<string, string> }
  constraints: SheetSmartArtInstruction[]; rules: SheetSmartArtInstruction[]; children: SmartArtProgramBox[]; shape?: SheetSmartArtInstruction; variables: Record<string, string>; order: number
  styleLabel?:string
}
export interface SmartArtProgramTrace { branches: Array<{ name: string; selected: boolean; value: string | number }>; visited: number; algorithms: string[]; operations: string[]; directionHandled: boolean }
export interface SmartArtProgramGraph { root: SmartArtProgramBox; points: ReadonlyMap<string, SmartArtProgramPoint>; trace: SmartArtProgramTrace }
const fail = (message: string): never => { throw new SheetShapeError('SHEET_SHAPE_SMARTART_PROGRAM', message) }
const words = (value?: string): string[] => value?.trim().split(/\s+/).filter(Boolean) ?? []
export function sheetSmartArtProgramPoints(data: SheetSmartArtData): Map<string, SmartArtProgramPoint> {
  const points = new Map<string, SmartArtProgramPoint>(), rootId = data.topology?.pointOrder.find(id => ['doc', 'document'].includes(data.topology!.points[id]!.kind)) ?? '__smart_art_document__'
  points.set(rootId, { id: rootId, kind: 'doc', childIds: [...data.rootNodeIds], order: 0 })
  const transition = (kind: 'sibTrans' | 'parTrans', sourceId: string, targetId: string, parentId: string, order: number) => {
    const logical = data.topology?.connectionOrder.map(id => data.topology!.connections[id]!).find(edge => kind === 'parTrans' ? edge.sourceId === sourceId && edge.targetId === targetId : edge.targetId === targetId && edge.sourceId === parentId), original = logical ? data.topology!.pointOrder.map(id => data.topology!.points[id]!).find(point => point.connectionId === logical.id && (kind === 'parTrans' ? ['parTrans', 'parentTransition'].includes(point.kind) : ['sibTrans', 'siblingTransition'].includes(point.kind))) : undefined,
      alias = kind === 'sibTrans' ? `__sib:${sourceId}:${targetId}` : `__par:${sourceId}:${targetId}`, point: SmartArtProgramPoint = { id: original?.id ?? alias, kind, sourceId, targetId, parentId, childIds: [], order }
    points.set(alias, point); if (original) points.set(original.id, point)
  }
  const add = (ids: string[], parentId: string) => {
    for (const [index, id] of ids.entries()) { const value = data.nodes[id]!; points.set(id, { id, kind: value.role === 'assistant' ? 'asst' : 'node', parentId, childIds: [...value.childIds], order: index }); add(value.childIds, id) }
    for (const [index, sourceId] of ids.entries()) {
      const targetId = ids[index + 1]
      if (targetId) transition('sibTrans', sourceId, targetId, parentId, index)
      if (parentId !== rootId) transition('parTrans', parentId, sourceId, parentId, index)
    }
  }
  add(data.rootNodeIds, rootId)
  return points
}
export function evaluateSheetSmartArtProgram(data: SheetSmartArtData): SmartArtProgramGraph | undefined {
  const definition = data.definitions?.layout ?? sheetSmartArtLayoutDefinition(data.layout.id); if (!definition) return
  const points = sheetSmartArtProgramPoints(data), document = [...points.values()].find(point => point.kind === 'doc')!, allNodes = [...points.values()].filter(point => point.kind === 'node' || point.kind === 'asst'),
    trace: SmartArtProgramTrace = { branches: [], visited: 0, algorithms: [], operations: [], directionHandled: false }, named = new Map<string, SheetSmartArtInstruction>(), seenOps = new Set<string>(), seenAlgorithms = new Set<string>()
  const indexInstructions = (instruction: SheetSmartArtInstruction) => { if (instruction.attributes.name) named.set(`${instruction.operation}:${instruction.attributes.name}`, instruction); instruction.children.forEach(indexInstructions) }; indexInstructions(definition)
  const descendants = (point: SmartArtProgramPoint): SmartArtProgramPoint[] => point.childIds.flatMap(id => { const child = points.get(id)!; return [child, ...descendants(child)] })
  const family = (point: SmartArtProgramPoint): SmartArtProgramPoint[] => point.parentId ? points.get(point.parentId)!.childIds.map(id => points.get(id)!) : [point]
  const kindMatches = (point: SmartArtProgramPoint, kind = 'all'): boolean => kind === 'all' || kind === 'node' && (point.kind === 'node' || point.kind === 'asst') || kind === 'nonAsst' && point.kind === 'node' || kind === 'asst' && point.kind === 'asst' || kind === point.kind
  const axis = (point: SmartArtProgramPoint, kind: string, pointType: string): SmartArtProgramPoint[] => {
    const siblings = family(point), sourceIndex = point.kind === 'sibTrans' ? point.order : siblings.findIndex(value => value.id === point.id), parent = point.parentId ? points.get(point.parentId) : undefined
    if (kind === 'self') return [point]
    if (kind === 'root') return [document]
    if (kind === 'par') return parent ? [parent] : []
    if (kind === 'ancst' || kind === 'ancstOrSelf') { const result = kind === 'ancstOrSelf' ? [point] : []; let current = parent; while (current) { result.push(current); current = current.parentId ? points.get(current.parentId) : undefined }; return result }
    if (kind === 'ch') {
      if (pointType === 'sibTrans') return point.childIds.slice(0, -1).map((id, index) => points.get(`__sib:${id}:${point.childIds[index + 1]}`)!).filter(Boolean)
      if (pointType === 'parTrans') return point.childIds.map(id => points.get(`__par:${point.id}:${id}`)!).filter(Boolean)
      return point.childIds.map(id => points.get(id)!)
    }
    if (kind === 'des' || kind === 'desOrSelf') return [...(kind === 'desOrSelf' ? [point] : []), ...descendants(point)]
    if (kind === 'followSib' || kind === 'precedSib') {
      if (pointType === 'sibTrans') { const indexes = kind === 'followSib' ? siblings.slice(Math.max(0, sourceIndex), -1) : siblings.slice(0, Math.max(0, sourceIndex)); return indexes.map(value => points.get(`__sib:${value.id}:${siblings[value.order + 1]?.id}`)!).filter(Boolean) }
      return kind === 'followSib' ? siblings.slice(sourceIndex + 1) : siblings.slice(0, sourceIndex).reverse()
    }
    if (kind === 'follow' || kind === 'preced') { const ordered = descendants(document), index = ordered.findIndex(value => value.id === point.id), children = new Set(descendants(point).map(value => value.id)); return kind === 'follow' ? ordered.slice(index + 1).filter(value => !children.has(value.id)) : ordered.slice(0, index).reverse() }
    fail(`未知SmartArt轴：${kind}。`)
  }
  const select = (instruction: SheetSmartArtInstruction, context: SmartArtProgramPoint): SmartArtProgramPoint[] => {
    const p = instruction.attributes, axes = words(p.axis), kinds = words(p.ptType), starts = words(p.st), counts = words(p.cnt), steps = words(p.step); let selected = [context]
    for (const [index, kind] of (axes.length ? axes : ['self']).entries()) {
      const type = kinds[index] ?? 'all', next = selected.flatMap(point => axis(point, kind, type).filter(value => kindMatches(value, type))), step = Number(steps[index] ?? 1), startValue = Number(starts[index] ?? 1), start = startValue < 0 ? Math.max(0, next.length + startValue) : Math.max(0, startValue - 1), count = Number(counts[index] ?? 0)
      if (!Number.isSafeInteger(step) || step === 0 || !Number.isSafeInteger(start) || !Number.isSafeInteger(count) || count < 0) fail('SmartArt迭代参数无效。')
      selected = []; for (let cursor = start; cursor >= 0 && cursor < next.length && (!count || selected.length < count); cursor += step) selected.push(next[cursor]!)
    }
    return selected
  }
  const condition = (instruction: SheetSmartArtInstruction, scope: SmartArtProgramScope): { selected: boolean; value: string | number } => {
    if (instruction.attributes.func === 'var' && instruction.attributes.arg === 'dir') trace.directionHandled = true
    const p = instruction.attributes, selected = select(instruction, scope.point), content = selected.filter(value => value.kind === 'node' || value.kind === 'asst'), getDepth = (point: SmartArtProgramPoint) => { let result = 0, value = point; while (value.parentId) { result++; value = points.get(value.parentId)! }; return result },
      position = scope.position, value = p.func === 'var' ? p.arg === 'dir' ? data.direction === 'rtl' ? 'rev' : 'norm' : scope.variables[p.arg ?? ''] ?? 'std'
        : p.func === 'cnt' ? selected.length : p.func === 'pos' ? position : p.func === 'revPos' ? scope.count - position + 1 : p.func === 'posOdd' ? position % 2 : p.func === 'posEven' ? 1 - position % 2
          : p.func === 'depth' ? getDepth(scope.point) : p.func === 'maxDepth' ? Math.max(0, ...content.flatMap(point => [point, ...descendants(point)]).map(getDepth)) : fail(`未知SmartArt条件函数：${p.func}。`),
      expected = typeof value === 'number' ? Number(p.val ?? 0) : p.val ?? '', comparison = p.op ?? 'equ', accepted = comparison === 'equ' ? value === expected : comparison === 'neq' ? value !== expected : comparison === 'gt' ? value > expected : comparison === 'gte' ? value >= expected : comparison === 'lt' ? value < expected : comparison === 'lte' ? value <= expected : fail('未知SmartArt比较运算。')
    return { selected: accepted, value }
  }
  let paintOrder = 0
  const box = (instruction: SheetSmartArtInstruction, scope: SmartArtProgramScope, depth: number): SmartArtProgramBox => {
    if (depth > 64) fail('SmartArt布局超过层级预算。')
    const result: SmartArtProgramBox = { name: instruction.attributes.name ?? `layout:${paintOrder}`, point: scope.point, nodeIds: allNodes.some(point => point.id === scope.point.id) ? [scope.point.id] : [], algorithm: { type: 'composite', parameters: {} }, constraints: [], rules: [], children: [], variables: { ...scope.variables }, order: paintOrder++ }
    const local = { ...scope, variables: result.variables }
    if(instruction.attributes.styleLbl)result.styleLabel=instruction.attributes.styleLbl
    const nativePoint = data.topology?.points[scope.point.id]
    if (nativePoint) {
      for (const name of nativePoint.layoutVariableOrder ?? Object.keys(nativePoint.layoutVariables ?? {})) { const value = nativePoint.layoutVariables?.[name]; if (value) result.variables[name] = value.val ?? value.value ?? '' }
      for (const name of ['dir', 'hierBranch', 'orgChart', 'chMax', 'chPref']) if (nativePoint.properties[name] !== undefined) result.variables[name] = nativePoint.properties[name]!
    }
    function execute(instructions: readonly SheetSmartArtInstruction[], environment: SmartArtProgramScope, referenceStack = new Set<string>()): void {
      for (const child of instructions) {
        if (++trace.visited > 250000 || paintOrder > 20000) fail('SmartArt布局程序超过计算预算。')
        seenOps.add(child.operation)
        if (child.operation === 'layoutNode') { result.children.push(box(child, { ...environment, variables: { ...environment.variables } }, depth + 1)); continue }
        if (child.operation === 'varLst') { for (const variable of child.children) environment.variables[variable.operation] = variable.attributes.val ?? (variable.operation === 'dir' ? data.direction === 'rtl' ? 'rev' : 'norm' : ''); continue }
        if (child.operation === 'choose') {
          let chosen = false
          for (const branch of child.children) { const state = branch.operation === 'else' ? { selected: !chosen, value: 'else' } : condition(branch, environment); trace.branches.push({ name: branch.attributes.name ?? `${trace.branches.length}`, selected: !chosen && state.selected, value: state.value }); if (!chosen && state.selected) { execute(branch.children, environment, referenceStack); chosen = true } }
          continue
        }
        if (child.operation === 'if' || child.operation === 'else') { if (child.operation === 'else' || condition(child, environment).selected) execute(child.children, environment, referenceStack); continue }
        if (child.operation === 'forEach') {
          const target = child.attributes.ref ? named.get(`forEach:${child.attributes.ref}`) : child, key = child.attributes.ref
          if (!target || key && referenceStack.has(key)) fail('SmartArt重复指令引用缺失或循环。')
          const iterator = child.attributes.axis || !key ? child : target, values = select(iterator, environment.point), stack = new Set(referenceStack); if (key) stack.add(key)
          for (const [index, point] of values.entries()) execute(target.children, { point, position: index + 1, count: values.length, variables: { ...environment.variables } }, stack)
          continue
        }
        if (child.operation === 'alg') { result.algorithm = { type: child.attributes.type ?? 'composite', parameters: Object.fromEntries(child.children.filter(value => value.operation === 'param').map(value => [value.attributes.type!, value.attributes.val ?? ''])) }; seenAlgorithms.add(result.algorithm.type); continue }
        if (child.operation === 'shape') { result.shape = child; continue }
        if (child.operation === 'presOf') { result.nodeIds = [...new Set(select(child, environment.point).filter(value => value.kind === 'node' || value.kind === 'asst').map(value => value.id))]; continue }
        if (child.operation === 'constrLst') { result.constraints.push(...child.children.filter(value => value.operation === 'constr')); continue }
        if (child.operation === 'ruleLst') { result.rules.push(...child.children.filter(value => value.operation === 'rule')); continue }
        if (child.operation === 'layoutDef') { execute(child.children, environment, referenceStack); continue }
        if (['title', 'desc', 'catLst', 'cat', 'sampData', 'styleData', 'clrData', 'dataModel', 'extLst', 'ext'].includes(child.operation)) continue
        // Definitions preserve all source instructions. Geometry-related
        // operations above are the executable standard subset of layoutDef.
        fail(`未知SmartArt布局指令：${child.operation}。`)
      }
    }
    execute(instruction.children, local); return result
  }
  const rootInstruction = definition.operation === 'layoutNode' ? definition : definition.children.find(child => child.operation === 'layoutNode')
  if (!rootInstruction) fail('SmartArt布局定义缺少根layoutNode。')
  const root = box(rootInstruction, { point: document, position: 1, count: 1, variables: { dir: data.direction === 'rtl' ? 'rev' : 'norm', hierBranch: 'std' } }, 0)
  trace.operations = [...seenOps]; trace.algorithms = [...seenAlgorithms]
  return { root, points, trace }
}
