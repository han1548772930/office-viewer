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
export interface SmartArtProgramPoint { id: string; kind: 'doc' | 'node' | 'asst' | 'sibTrans' | 'parTrans' | 'pres'; parentId?: string; sourceId?: string; targetId?: string; childIds: string[]; order: number; terminal?: boolean; presentationIds?: string[]; dataNodeIds?: string[] }
export interface SmartArtProgramScope { point: SmartArtProgramPoint; position: number; count: number; variables: Record<string, string> }
export interface SmartArtProgramBox {
  name: string; point: SmartArtProgramPoint; nodeIds: string[]; algorithm: { type: string; parameters: Record<string, string> }
  constraints: SheetSmartArtInstruction[]; rules: SheetSmartArtInstruction[]; children: SmartArtProgramBox[]; shape?: SheetSmartArtInstruction; variables: Record<string, string>; order: number
  styleLabel?: string; moveWith?: string; childOrder?: 'b' | 't'
}
export interface SmartArtProgramTrace { branches: Array<{ name: string; selected: boolean; value: string | number }>; visited: number; algorithms: string[]; operations: string[]; directionHandled: boolean }
export interface SmartArtProgramGraph { root: SmartArtProgramBox; points: ReadonlyMap<string, SmartArtProgramPoint>; trace: SmartArtProgramTrace }
const fail = (message: string): never => { throw new SheetShapeError('SHEET_SHAPE_SMARTART_PROGRAM', message) }
const words = (value?: string): string[] => value?.trim().split(/\s+/).filter(Boolean) ?? []
export function sheetSmartArtProgramPoints(data: SheetSmartArtData): Map<string, SmartArtProgramPoint> {
  const points = new Map<string, SmartArtProgramPoint>(), rootId = data.topology?.pointOrder.find(id => ['doc', 'document'].includes(data.topology!.points[id]!.kind)) ?? '__smart_art_document__'
  points.set(rootId, { id: rootId, kind: 'doc', childIds: [...data.rootNodeIds], order: 0 })
  const logicalByChild = new Map((data.topology?.connectionOrder ?? []).map(id => data.topology!.connections[id]!)
    .filter(edge => !edge.kind || ['parOf', 'parentChild', 'parent-child'].includes(edge.kind)).map(edge => [edge.targetId, edge]))
  const nativeTransitions = new Map<string, NonNullable<SheetSmartArtData['topology']>['points'][string]>()
  for (const id of data.topology?.pointOrder ?? []) {
    const point = data.topology!.points[id]!, kind = ['parTrans', 'parentTransition'].includes(point.kind) ? 'parTrans' : ['sibTrans', 'siblingTransition'].includes(point.kind) ? 'sibTrans' : undefined
    if (kind && point.connectionId) nativeTransitions.set(`${kind}:${point.connectionId}`, point)
  }
  const transition = (kind: 'sibTrans' | 'parTrans', sourceId: string, targetId: string | undefined, parentId: string, order: number) => {
    // A sibling transition belongs to the source child's parent relation. The
    // final relation can carry a real transition too (hideLastTrans="0").
    const logical = logicalByChild.get(kind === 'parTrans' ? targetId! : sourceId), nativeId = logical?.properties?.[kind === 'parTrans' ? 'parTransId' : 'sibTransId'],
      original = nativeId ? data.topology?.points[nativeId] : logical ? nativeTransitions.get(`${kind}:${logical.id}`) : undefined,
      alias = kind === 'sibTrans' ? `__sib:${sourceId}:${targetId ?? ''}` : `__par:${sourceId}:${targetId}`, point: SmartArtProgramPoint = { id: original?.id ?? alias, kind, sourceId, ...(targetId ? { targetId } : { terminal: true }), parentId, childIds: [], order }
    points.set(alias, point); if (original) points.set(original.id, point)
  }
  const add = (ids: string[], parentId: string) => {
    for (const [index, id] of ids.entries()) { const value = data.nodes[id]!; points.set(id, { id, kind: value.role === 'assistant' ? 'asst' : 'node', parentId, childIds: [...value.childIds], order: index }); add(value.childIds, id) }
    for (const [index, sourceId] of ids.entries()) {
      const targetId = ids[index + 1]
      transition('sibTrans', sourceId, targetId, parentId, index)
      transition('parTrans', parentId, sourceId, parentId, index)
    }
  }
  add(data.rootNodeIds, rootId)
  const presentations: SmartArtProgramPoint[] = []
  for (const id of data.topology?.pointOrder ?? []) if (['pres', 'presentation'].includes(data.topology!.points[id]!.kind)) {
    if (points.has(id)) fail('SmartArt呈现点与逻辑/过渡点身份冲突。')
    const point: SmartArtProgramPoint = { id, kind: 'pres', childIds: [], dataNodeIds: [], order: presentations.length }; presentations.push(point); points.set(id, point)
  }
  const links = (data.topology?.connectionOrder ?? []).map(id => data.topology!.connections[id]!).sort((a, b) => a.sourceOrder - b.sourceOrder || a.targetOrder - b.targetOrder)
  for (const edge of links) {
    const source = points.get(edge.sourceId), target = points.get(edge.targetId); if (!source || !target) continue
    if (edge.kind === 'presOf' && target.kind === 'pres' && (source.kind === 'node' || source.kind === 'asst')) {
      if (!target.dataNodeIds!.includes(source.id)) target.dataNodeIds!.push(source.id)
      if (!source.presentationIds?.includes(target.id)) (source.presentationIds ??= []).push(target.id)
    } else if (edge.kind === 'presParOf' && target.kind === 'pres' && (source.kind === 'pres' || source.kind === 'doc')) {
      if (target.parentId && target.parentId !== source.id) fail('SmartArt呈现点存在多个父节点。')
      target.parentId = source.id; target.order = edge.sourceOrder
      if (source.kind === 'pres') { if (!source.childIds.includes(target.id)) source.childIds.push(target.id) }
      else if (!source.presentationIds?.includes(target.id)) (source.presentationIds ??= []).push(target.id)
    }
  }
  for (const point of presentations) if (!point.parentId) { point.parentId = rootId; (points.get(rootId)!.presentationIds ??= []).push(point.id) }
  // Persisted srcOrd defines the sibling order, while pointOrder is the
  // deterministic tie breaker for orphan presentation roots.
  for (const point of presentations) point.childIds.sort((a, b) => points.get(a)!.order - points.get(b)!.order)
  const document = points.get(rootId)!
  document.presentationIds?.sort((a, b) => points.get(a)!.order - points.get(b)!.order)
  for (const point of presentations) point.order = (point.parentId === rootId ? document.presentationIds! : points.get(point.parentId!)!.childIds).indexOf(point.id)
  const visited = new Set<string>(), visiting = new Set<string>()
  const visitPresentation = (point: SmartArtProgramPoint, depth: number) => {
    if (depth > 64 || visiting.has(point.id)) fail('SmartArt呈现关系存在循环或超过深度预算。')
    if (visited.has(point.id)) return
    visiting.add(point.id); point.childIds.forEach(id => visitPresentation(points.get(id)!, depth + 1)); visiting.delete(point.id); visited.add(point.id)
  }
  presentations.forEach(point => visitPresentation(point, 0))
  return points
}
export function evaluateSheetSmartArtProgram(data: SheetSmartArtData): SmartArtProgramGraph | undefined {
  const definition = data.definitions?.layout ?? sheetSmartArtLayoutDefinition(data.layout.id); if (!definition) return
  const points = sheetSmartArtProgramPoints(data), document = [...points.values()].find(point => point.kind === 'doc')!, allNodes = [...points.values()].filter(point => point.kind === 'node' || point.kind === 'asst'),
    trace: SmartArtProgramTrace = { branches: [], visited: 0, algorithms: [], operations: [], directionHandled: false }, named = new Map<string, SheetSmartArtInstruction>(), seenOps = new Set<string>(), seenAlgorithms = new Set<string>()
  const indexInstructions = (instruction: SheetSmartArtInstruction) => { if (instruction.attributes.name) named.set(`${instruction.operation}:${instruction.attributes.name}`, instruction); instruction.children.forEach(indexInstructions) }; indexInstructions(definition)
  const descendants = (point: SmartArtProgramPoint): SmartArtProgramPoint[] => point.childIds.flatMap(id => { const child = points.get(id)!; return [child, ...descendants(child)] })
  const family = (point: SmartArtProgramPoint): SmartArtProgramPoint[] => {
    const parent = point.parentId ? points.get(point.parentId) : undefined
    return parent ? (point.kind === 'pres' && parent.kind !== 'pres' ? parent.presentationIds ?? [] : parent.childIds).map(id => points.get(id)!) : [point]
  }
  const transitionSiblings = (point: SmartArtProgramPoint): SmartArtProgramPoint[] => {
    const seen = new Set<string>(), result: SmartArtProgramPoint[] = [], siblings = family(point)
    const add = (value: SmartArtProgramPoint | undefined) => { if (value && !seen.has(value.id)) { result.push(value); seen.add(value.id) } }
    for (const [index, value] of siblings.entries()) {
      add(points.get(`__par:${value.parentId}:${value.id}`)); add(value); add(points.get(`__sib:${value.id}:${siblings[index + 1]?.id ?? ''}`))
    }
    return result
  }
  const presentationDescendants = (roots: readonly SmartArtProgramPoint[]): SmartArtProgramPoint[] => {
    const result: SmartArtProgramPoint[] = [], seen = new Set<string>()
    const visit = (point: SmartArtProgramPoint) => { if (seen.has(point.id)) return; seen.add(point.id); result.push(point); for (const id of point.childIds) visit(points.get(id)!) }
    roots.forEach(visit); return result
  }
  const presentationChildren = (point: SmartArtProgramPoint): SmartArtProgramPoint[] => (point.kind === 'pres' ? point.childIds : point.presentationIds ?? []).map(id => points.get(id)!)
  const kindMatches = (point: SmartArtProgramPoint, kind = 'all'): boolean => kind === 'all' || kind === 'node' && (point.kind === 'node' || point.kind === 'asst') || (kind === 'nonAsst' || kind === 'norm') && point.kind === 'node' || kind === 'nonNorm' && point.kind !== 'node' || kind === point.kind
  const axis = (point: SmartArtProgramPoint, kind: string, pointType: string): SmartArtProgramPoint[] => {
    const siblings = point.kind !== 'pres' && (pointType === 'sibTrans' || pointType === 'parTrans' || point.kind === 'sibTrans' || point.kind === 'parTrans') ? transitionSiblings(point) : family(point),
      sourceIndex = siblings.findIndex(value => value.id === point.id), parent = point.parentId ? points.get(point.parentId) : undefined
    if (kind === 'self') return [point]
    if (kind === 'none') return []
    if (kind === 'root') return [document]
    if (kind === 'par') return parent ? [parent] : []
    if (kind === 'ancst' || kind === 'ancstOrSelf') { const result = kind === 'ancstOrSelf' ? [point] : []; let current = parent; while (current) { result.push(current); current = current.parentId ? points.get(current.parentId) : undefined }; return result }
    if (kind === 'ch') {
      if (pointType === 'pres') return presentationChildren(point)
      if (pointType === 'sibTrans') return point.childIds.map((id, index) => points.get(`__sib:${id}:${point.childIds[index + 1] ?? ''}`)!).filter(Boolean)
      if (pointType === 'parTrans') return point.childIds.map(id => points.get(`__par:${point.id}:${id}`)!).filter(Boolean)
      return point.childIds.map(id => points.get(id)!)
    }
    if (kind === 'des' || kind === 'desOrSelf') {
      if (pointType === 'pres') {
        return presentationDescendants(point.kind === 'pres' ? kind === 'desOrSelf' ? [point] : presentationChildren(point) : [point, ...descendants(point)].flatMap(presentationChildren))
      }
      if (pointType === 'sibTrans' || pointType === 'parTrans') return [point, ...descendants(point)].flatMap(parent => axis(parent, 'ch', pointType))
      return [...(kind === 'desOrSelf' ? [point] : []), ...descendants(point)]
    }
    if (kind === 'followSib' || kind === 'precedSib') {
      const peers = kind === 'followSib' ? siblings.slice(sourceIndex + 1) : siblings.slice(0, Math.max(0, sourceIndex))
      return pointType === 'pres' && point.kind !== 'pres' ? peers.flatMap(presentationChildren) : peers
    }
    if (kind === 'follow' || kind === 'preced') {
      // ECMA-376 21.4.7.6 defines these as peers and the peers' descendants.
      // A global document-order slice incorrectly includes ancestors, uncles
      // and the context node's own descendants.
      const peers = kind === 'follow' ? siblings.slice(sourceIndex + 1) : siblings.slice(0, Math.max(0, sourceIndex))
      if (pointType === 'pres') return presentationDescendants(point.kind === 'pres' ? peers : peers.flatMap(value => [value, ...descendants(value)].flatMap(presentationChildren)))
      if (pointType === 'sibTrans' || pointType === 'parTrans') return peers.flatMap(value => [value, ...[value, ...descendants(value)].flatMap(value => axis(value, 'ch', pointType))])
      return peers.flatMap(value => [value, ...descendants(value)])
    }
    fail(`未知SmartArt轴：${kind}。`)
  }
  const select = (instruction: SheetSmartArtInstruction, context: SmartArtProgramPoint): SmartArtProgramPoint[] => {
    const p = instruction.attributes, axes = words(p.axis), kinds = words(p.ptType), starts = words(p.st), counts = words(p.cnt), steps = words(p.step), hideLast = words(p.hideLastTrans); let selected = [context]
    for (const [index, kind] of (axes.length ? axes : ['self']).entries()) {
      const type = kinds[index] ?? 'all', step = Number(steps[index] ?? 1), startValue = Number(starts[index] ?? 1), count = Number(counts[index] ?? 0), showLast = ['0', 'false'].includes(hideLast[index] ?? '')
      if (!Number.isSafeInteger(step) || step === 0 || !Number.isSafeInteger(startValue) || !Number.isSafeInteger(count) || count < 0) fail('SmartArt迭代参数无效。')
      // Each axis operates on each current point's data set. Applying cnt to
      // their flattened union loses all but the first parent's children.
      selected = selected.flatMap(point => {
        const next = axis(point, kind, type).filter(value => kindMatches(value, type) && (showLast || !value.terminal)),
          start = startValue < 0 ? next.length + startValue : Math.max(0, startValue - 1), result: SmartArtProgramPoint[] = []
        for (let cursor = start; cursor >= 0 && cursor < next.length && (!count || result.length < count); cursor += step) result.push(next[cursor]!)
        return result
      })
      if (selected.length > 20000) fail('SmartArt选择范围超过布局预算。')
    }
    return selected
  }
  const condition = (instruction: SheetSmartArtInstruction, scope: SmartArtProgramScope): { selected: boolean; value: string | number } => {
    if (instruction.attributes.func === 'var' && instruction.attributes.arg === 'dir') trace.directionHandled = true
    const p = instruction.attributes, selected = select(instruction, scope.point), content = selected.filter(value => value.kind === 'node' || value.kind === 'asst' || value.kind === 'pres'), getDepth = (point: SmartArtProgramPoint) => { let result = 0, value = point; while (value.parentId) { result++; value = points.get(value.parentId)! }; return result },
      position = scope.position, value = p.func === 'var' ? p.arg === 'dir' ? data.direction === 'rtl' ? 'rev' : 'norm' : scope.variables[p.arg ?? ''] ?? 'std'
        : p.func === 'cnt' ? selected.length : p.func === 'pos' ? position : p.func === 'revPos' ? scope.count - position + 1 : p.func === 'posOdd' ? position % 2 : p.func === 'posEven' ? 1 - position % 2
          : p.func === 'depth' ? getDepth(scope.point) : p.func === 'maxDepth' ? Math.max(0, ...content.flatMap(point => [point, ...descendants(point)]).map(getDepth)) : fail(`未知SmartArt条件函数：${p.func}。`),
      expected = typeof value === 'number' ? Number(p.val ?? 0) : p.val ?? '', comparison = p.op ?? 'equ', accepted = comparison === 'equ' ? value === expected : comparison === 'neq' ? value !== expected : comparison === 'gt' ? value > expected : comparison === 'gte' ? value >= expected : comparison === 'lt' ? value < expected : comparison === 'lte' ? value <= expected : fail('未知SmartArt比较运算。')
    return { selected: accepted, value }
  }
  let paintOrder = 0
  const box = (instruction: SheetSmartArtInstruction, scope: SmartArtProgramScope, depth: number): SmartArtProgramBox => {
    if (depth > 64) fail('SmartArt布局超过层级预算。')
    const result: SmartArtProgramBox = { name: instruction.attributes.name ?? `layout:${paintOrder}`, point: scope.point, nodeIds: scope.point.kind === 'pres' ? [...scope.point.dataNodeIds ?? []] : allNodes.some(point => point.id === scope.point.id) ? [scope.point.id] : [], algorithm: { type: 'composite', parameters: {} }, constraints: [], rules: [], children: [], variables: { ...scope.variables }, order: paintOrder++ }
    const local = { ...scope, variables: result.variables }
    if (instruction.attributes.styleLbl) result.styleLabel = instruction.attributes.styleLbl
    if (instruction.attributes.moveWith) result.moveWith = instruction.attributes.moveWith
    if (instruction.attributes.chOrder === 'b' || instruction.attributes.chOrder === 't') result.childOrder = instruction.attributes.chOrder
    const nativePoint = data.topology?.points[scope.point.id]
    if (nativePoint) {
      for (const name of nativePoint.layoutVariableOrder ?? Object.keys(nativePoint.layoutVariables ?? {})) { const value = nativePoint.layoutVariables?.[name]; if (value) result.variables[name] = value.val ?? value.value ?? '' }
      for (const name of ['dir', 'hierBranch', 'orgChart', 'chMax', 'chPref']) if (nativePoint.properties[name] !== undefined) result.variables[name] = nativePoint.properties[name]!
    }
    const pointVariables = new Set([...(nativePoint?.layoutVariableOrder ?? Object.keys(nativePoint?.layoutVariables ?? {})),
      ...['dir', 'hierBranch', 'orgChart', 'chMax', 'chPref'].filter(name => nativePoint?.properties[name] !== undefined)])
    function execute(instructions: readonly SheetSmartArtInstruction[], environment: SmartArtProgramScope, referenceStack = new Set<string>()): void {
      for (const child of instructions) {
        if (++trace.visited > 250000 || paintOrder > 20000) fail('SmartArt布局程序超过计算预算。')
        seenOps.add(child.operation)
        if (child.operation === 'layoutNode') { result.children.push(box(child, { ...environment, variables: { ...environment.variables } }, depth + 1)); continue }
        if (child.operation === 'varLst') { for (const variable of child.children) if (!pointVariables.has(variable.operation)) environment.variables[variable.operation] = variable.attributes.val ?? (variable.operation === 'dir' ? data.direction === 'rtl' ? 'rev' : 'norm' : ''); continue }
        if (child.operation === 'choose') {
          let chosen = false
          for (const branch of child.children) { const state = chosen ? { selected: false, value: 'skipped' } : branch.operation === 'else' ? { selected: true, value: 'else' } : condition(branch, environment); trace.branches.push({ name: branch.attributes.name ?? `${trace.branches.length}`, selected: state.selected, value: state.value }); if (state.selected) { execute(branch.children, environment, referenceStack); chosen = true } }
          continue
        }
        if (child.operation === 'if' || child.operation === 'else') { if (child.operation === 'else' || condition(child, environment).selected) execute(child.children, environment, referenceStack); continue }
        if (child.operation === 'forEach') {
          const target = child.attributes.ref ? named.get(`forEach:${child.attributes.ref}`) : child, key = child.attributes.ref
          if (!target || key && referenceStack.has(key)) fail('SmartArt重复指令引用缺失或循环。')
          const iterator = key ? { ...target, attributes: { ...target.attributes, ...child.attributes } } : child, values = select(iterator, environment.point), stack = new Set(referenceStack); if (key) stack.add(key)
          for (const [index, point] of values.entries()) execute(target.children, { point, position: index + 1, count: values.length, variables: { ...environment.variables } }, stack)
          continue
        }
        if (child.operation === 'alg') { result.algorithm = { type: child.attributes.type ?? 'composite', parameters: Object.fromEntries(child.children.filter(value => value.operation === 'param').map(value => [value.attributes.type!, value.attributes.val ?? ''])) }; seenAlgorithms.add(result.algorithm.type); continue }
        if (child.operation === 'shape') { result.shape = child; continue }
        if (child.operation === 'presOf') { result.nodeIds = [...new Set(select(child, environment.point).flatMap(value => value.kind === 'node' || value.kind === 'asst' ? [value.id] : value.kind === 'pres' ? value.dataNodeIds ?? [] : []))]; continue }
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
