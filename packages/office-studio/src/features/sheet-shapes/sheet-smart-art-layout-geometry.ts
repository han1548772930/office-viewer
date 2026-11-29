import type { SheetSmartArtInstruction, SheetSmartArtPresentationShape } from '../../domain/sheet-shapes.ts'
import type { SmartArtProgramBox } from './sheet-smart-art-program.ts'
import { SheetShapeError } from './sheet-shape-model.ts'

export type SmartArtRect = SheetSmartArtPresentationShape['geometry']
export interface SmartArtLayoutGeometry { bounds: Map<SmartArtProgramBox, SmartArtRect>; metrics: Map<SmartArtProgramBox, Record<string, number>> }
const positive = (value: number, minimum = .01) => Math.max(minimum, Number.isFinite(value) ? value : minimum)
const numeric = (value: string | undefined, fallback = 0) => { const result = Number(value); return value === undefined || value === '' || !Number.isFinite(result) ? fallback : result }
const intrinsic = (box: SmartArtProgramBox): number => positive(numeric(box.algorithm.parameters.ar, 1))
const property = (rect: SmartArtRect, key: string, metrics: Record<string, number>): number => key === 'l' ? rect.left : key === 't' ? rect.top : key === 'w' || key === 'wArH' ? rect.width : key === 'h' || key === 'hArH' ? rect.height : key === 'r' ? rect.left + rect.width : key === 'b' ? rect.top + rect.height : key === 'ctrX' ? rect.left + rect.width / 2 : key === 'ctrY' ? rect.top + rect.height / 2 : key === 'diam' ? Math.min(rect.width, rect.height) : metrics[key] ?? 0
const scalar = (key: string) => key === 'primFontSz' || key === 'secFontSz' || key.endsWith('Marg')
function setProperty(rect: SmartArtRect, key: string, value: number, metrics: Record<string, number>): void {
  if (!Number.isFinite(value)) return
  if (key === 'w' || key === 'wArH') rect.width = positive(value)
  else if (key === 'h' || key === 'hArH') rect.height = positive(value)
  else if (key === 'l') rect.left = value
  else if (key === 't') rect.top = value
  else if (key === 'r') rect.left = value - rect.width
  else if (key === 'b') rect.top = value - rect.height
  else if (key === 'ctrX') rect.left = value - rect.width / 2
  else if (key === 'ctrY') rect.top = value - rect.height / 2
  else if (key === 'diam') rect.width = rect.height = positive(value)
  else metrics[key] = value
}
const descendants = (box: SmartArtProgramBox): SmartArtProgramBox[] => box.children.flatMap(child => [child, ...descendants(child)])
function targets(box: SmartArtProgramBox, instruction: SheetSmartArtInstruction, reference = false): SmartArtProgramBox[] {
  const attributes = instruction.attributes, name = attributes[reference ? 'refForName' : 'forName'], axis = attributes[reference ? 'refFor' : 'for'], kind = attributes[reference ? 'refPtType' : 'ptType'],
    candidates = axis === 'des' ? descendants(box) : axis === 'ch' ? box.children : [box]
  return candidates.filter(value => (!name || value.name === name) && (!kind || kind === 'all' || kind === 'node' && (value.point.kind === 'node' || value.point.kind === 'asst') || value.point.kind === kind || (kind === 'nonAsst' || kind === 'norm') && value.point.kind === 'node' || kind === 'nonNorm' && value.point.kind !== 'node'))
}
/** Resolve the active named coordinate graph. All standard scalar constraints
 * are retained, including user variables, offsets, margins and font metrics. */
function constrain(box: SmartArtProgramBox, parent: SmartArtRect, local: Map<SmartArtProgramBox, SmartArtRect>, metrics: Map<SmartArtProgramBox, Record<string, number>>, onlyMetrics = false): SmartArtRect {
  const own = { left: 0, top: 0, width: parent.width, height: parent.height }, rect = (value: SmartArtProgramBox) => value === box ? own : local.get(value), measure = (value: SmartArtProgramBox) => { if (!metrics.has(value)) metrics.set(value, {}); return metrics.get(value)! }, constraints = box.constraints
  for (let pass = 0; pass < 24; pass++) {
    let delta = 0
    for (const instruction of constraints) {
      const p = instruction.attributes, type = p.type; if (!type || onlyMetrics && !scalar(type) && !type.startsWith('user') && !type.endsWith('Off')) continue
      const selected = targets(box, instruction), references = targets(box, instruction, true), explicit = p.val === undefined ? undefined : Number(p.val), factor = numeric(p.fact, 1)
      // INF represents an unconstrained extent, and NaN an absent numerical
      // request. Neither may fall through to an unrelated parent dimension.
      if (explicit !== undefined && !Number.isFinite(explicit)) continue
      for (const [index, value] of selected.entries()) {
        const targetRect = rect(value); if (!targetRect) continue
        const matching = references.filter(ref => ref.point.id === value.point.id), ref = matching[index] ?? matching[0] ?? references[index] ?? references[0]
        if (explicit === undefined && (!ref || !rect(ref))) continue
        const refRect = ref ? rect(ref)! : own, old = property(targetRect, type, measure(value)), desired = explicit ?? property(refRect, p.refType ?? type, measure(ref!)) * factor,
          op = p.op ?? 'equ', next = op === 'lte' ? Math.min(old, desired) : op === 'gte' ? Math.max(old, desired) : desired
        setProperty(targetRect, type, next, measure(value)); delta = Math.max(delta, Math.abs(old - next))
      }
    }
    if (delta < .0001) break
  }
  for (const instruction of box.rules) {
    const p = instruction.attributes, type = p.type; if (!type) continue
    for (const target of targets(box, instruction)) { const targetRect = rect(target); if (!targetRect) continue; const m = measure(target), value = property(targetRect, type, m), floor = numeric(p.val, Number.NEGATIVE_INFINITY), ceiling = numeric(p.max, Number.POSITIVE_INFINITY); setProperty(targetRect, type, Math.min(ceiling, Math.max(floor, value)), m) }
  }
  return own
}
function direction(box: SmartArtProgramBox): { horizontal: boolean; reverse: boolean; bottom: boolean } {
  const p = box.algorithm.parameters, value = p.linDir ?? p.secLinDir ?? 'fromL'
  return { horizontal: value === 'fromL' || value === 'fromR', reverse: value === 'fromR' || value === 'fromB', bottom: value === 'fromB' }
}
export function layoutSheetSmartArtProgramGeometry(root: SmartArtProgramBox, viewport: { width: number; height: number }): SmartArtLayoutGeometry {
  const bounds = new Map<SmartArtProgramBox, SmartArtRect>(), metrics = new Map<SmartArtProgramBox, Record<string, number>>()
  const arrange = (box: SmartArtProgramBox, given: SmartArtRect): void => {
    if (!metrics.has(box)) metrics.set(box, {})
    const own = constrain(box, given, new Map(), metrics), frame = { ...given, left: given.left + own.left, top: given.top + own.top, width: own.width, height: own.height }
    bounds.set(box, frame)
    const children = box.children, local = new Map<SmartArtProgramBox, SmartArtRect>(), p = box.algorithm.parameters, algorithm = box.algorithm.type, ownMetrics = metrics.get(box)!, main = direction(box)
    for (const child of children) local.set(child, { left: 0, top: 0, width: frame.width, height: frame.height })
    constrain(box, frame, local, metrics)
    const gapValue = ownMetrics.sp ?? ownMetrics.sibSp, gap = gapValue === undefined ? Math.min(frame.width, frame.height) * .035 : Math.max(0, gapValue), n = children.length
    if (algorithm === 'lin' || algorithm === 'hierChild') {
      const horizontal = algorithm === 'hierChild' ? p.linDir ? main.horizontal : true : main.horizontal, total = horizontal ? frame.width : frame.height, cross = horizontal ? frame.height : frame.width,
        startPad = positive(ownMetrics.begPad ?? 0, 0), endPad = positive(ownMetrics.endPad ?? 0, 0), available = positive(total - startPad - endPad - gap * Math.max(0, n - 1)), weights = children.map(child => { const rect = local.get(child)!; return horizontal ? positive(rect.width) : positive(rect.height) }), weightSum = weights.reduce((sum, value) => sum + value, 0)
      let offset = startPad
      for (const [index, child] of children.entries()) {
        const extent = available * weights[index]! / positive(weightSum), rect = local.get(child)!, aspect = intrinsic(child), constrainedCross = horizontal ? rect.height : rect.width,
          crossSize = Math.min(cross, constrainedCross, child.algorithm.type === 'cycle' || child.algorithm.type === 'sp' ? horizontal ? extent / aspect : extent * aspect : cross), alignment = horizontal ? p.vertAlign ?? p.nodeVertAlign : p.horzAlign ?? p.nodeHorzAlign, crossOffset = alignment === 't' || alignment === 'l' ? 0 : alignment === 'b' || alignment === 'r' ? cross - crossSize : (cross - crossSize) / 2,
          position = main.reverse ? total - offset - extent : offset
        local.set(child, horizontal ? { left: position, top: crossOffset, width: extent, height: positive(crossSize) } : { left: crossOffset, top: position, width: positive(crossSize), height: extent }); offset += extent + gap
      }
    } else if (algorithm === 'snake') {
      const columnFlow = p.flowDir === 'col', itemAspect = children.reduce((sum, child) => sum + intrinsic(child), 0) / Math.max(1, n), fixed = p.bkpt === 'fixed' ? Math.max(1, Math.floor(numeric(p.bkPtFixedVal, 1))) : undefined,
        hasExtent = box.constraints.some(instruction => instruction.attributes.type === (columnFlow ? 'h' : 'w') && targets(box, instruction).some(value => value !== box)),
        canvasLimit = p.bkpt === 'endCnv' && hasExtent ? Math.max(1, Math.floor(((columnFlow ? frame.height : frame.width) + gap) / positive(Math.max(...children.map(child => columnFlow ? local.get(child)!.height : local.get(child)!.width), .01) + gap))) : undefined,
        perLine = fixed ?? canvasLimit, columns = Math.max(1, columnFlow ? Math.ceil(n / (perLine ?? Math.max(1, Math.ceil(Math.sqrt(n * frame.height / frame.width * itemAspect))))) : perLine ?? Math.max(1, Math.ceil(Math.sqrt(n * frame.width / frame.height / positive(itemAspect))))),
        rows = Math.max(1, Math.ceil(n / columns)), width = positive((frame.width - gap * (columns - 1)) / columns), height = positive((frame.height - gap * (rows - 1)) / rows), grow = p.grDir ?? 'tL'
      for (const [index, child] of children.entries()) {
        let col = columnFlow ? Math.floor(index / rows) : index % columns, row = columnFlow ? index % rows : Math.floor(index / columns)
        if (p.contDir === 'revDir' && (columnFlow ? col : row) % 2) { if (columnFlow) row = rows - row - 1; else col = columns - col - 1 }
        if (grow.endsWith('R')) col = columns - col - 1; if (grow.startsWith('b')) row = rows - row - 1
        const count = Math.min(columnFlow ? rows : columns, n - (columnFlow ? Math.floor(index / rows) * rows : Math.floor(index / columns) * columns)), missing = (columnFlow ? rows : columns) - count,
          aligned = p.off === 'ctr' ? missing * (columnFlow ? height + gap : width + gap) / 2 : 0
        local.set(child, { left: col * (width + gap) + (columnFlow ? 0 : grow.endsWith('R') ? -aligned : aligned), top: row * (height + gap) + (columnFlow ? grow.startsWith('b') ? -aligned : aligned : 0), width, height })
      }
    } else if (algorithm === 'cycle') {
      const centerName = p.ctrShpMap, center = centerName === 'fNode' ? children.find(child => child.algorithm.type !== 'conn' && child.point.kind !== 'parTrans' && child.point.kind !== 'sibTrans') : centerName && centerName !== 'none' ? children.find(child => child.name === centerName) : undefined,
        orbit = children.filter(child => child !== center), diameter = Math.min(frame.width, frame.height), extent = Math.min(diameter / 2.8, diameter / Math.max(2.8, orbit.length / 2)),
        rx = positive((frame.width - extent) / 2), ry = positive((frame.height - extent) / 2), start = numeric(p.stAng, -90) * Math.PI / 180, span = numeric(p.spanAng, 360) * Math.PI / 180, closed = Math.abs(Math.abs(span) - Math.PI * 2) < .001, denominator = Math.max(1, orbit.length - (closed ? 0 : 1))
      for (const [index, child] of orbit.entries()) { const angle = start + span * index / denominator, aspect = intrinsic(child), width = extent, height = Math.min(extent / aspect, frame.height); local.set(child, { left: frame.width / 2 + Math.cos(angle) * rx - width / 2, top: frame.height / 2 + Math.sin(angle) * ry - height / 2, width, height, ...(p.rotPath === 'alongPath' ? { rotation: angle * 180 / Math.PI + 90 } : {}) }) }
      if (center) { const requested = local.get(center)!, width = Math.min(requested.width, extent), height = Math.min(requested.height, extent / intrinsic(center)); local.set(center, { left: (frame.width - width) / 2, top: (frame.height - height) / 2, width, height }) }
    } else if (algorithm === 'hierRoot') {
      const level = (child: SmartArtProgramBox) => { let point = child.point, depth = 0; while (point.parentId && point.kind !== 'doc') { depth++; const ancestor = findPoint(root, point.parentId); if (!ancestor) break; point = ancestor }; return depth }, levels = new Map<number, SmartArtProgramBox[]>()
      for (const child of children) { const depth = level(child); levels.set(depth, [...levels.get(depth) ?? [], child]) }
      const rowHeight = positive((frame.height - gap * Math.max(0, levels.size - 1)) / Math.max(1, levels.size)), sorted = [...levels.keys()].sort((a, b) => a - b)
      for (const [row, depth] of sorted.entries()) { const values = levels.get(depth)!, assistants = values.filter(value => value.point.kind === 'asst'), content = values.filter(value => value.point.kind !== 'asst'), width = positive((frame.width - gap * Math.max(0, values.length - 1)) / Math.max(1, values.length)); for (const [index, child] of [...content, ...assistants].entries()) local.set(child, { left: index * (width + gap), top: row * (rowHeight + gap) + (child.point.kind === 'asst' ? rowHeight * .25 : 0), width, height: child.point.kind === 'asst' ? rowHeight * .75 : rowHeight }) }
    } else if (algorithm === 'pyra') {
      const height = positive((frame.height - gap * Math.max(0, n - 1)) / Math.max(1, n)), reverse = p.linDir === 'fromB'
      for (const [index, child] of children.entries()) { const row = reverse ? n - index - 1 : index, width = frame.width * (row + 1) / Math.max(1, n); local.set(child, { left: (frame.width - width) / 2, top: row * (height + gap), width, height }) }
    } else if (!['composite', 'sp', 'tx', 'conn'].includes(algorithm)) throw new SheetShapeError('SHEET_SHAPE_SMARTART_ALGORITHM', `未知SmartArt布局算法：${algorithm}。`)
    // Absolute named constraints apply after packing only to composites. Flow
    // extents above normalize their relative requests into the available frame.
    constrain(box, frame, local, metrics, algorithm !== 'composite')
    for (const [child, rect] of local) arrange(child, { ...rect, left: rect.left + frame.left, top: rect.top + frame.top, ...(rect.rotation === undefined ? {} : { rotation: rect.rotation + (frame.rotation ?? 0) }) })
  }
  arrange(root, { left: 0, top: 0, width: viewport.width, height: viewport.height })
  // Parent composite constraints may address named grandchildren and cousins.
  // Resolve those after the first layout pass and carry every affine change
  // through the affected subtree; direct children are not the graph boundary.
  const refine = (box: SmartArtProgramBox): void => {
    const frame = bounds.get(box)!, nested = descendants(box), local = new Map(nested.map(child => { const rect = bounds.get(child)!; return [child, { ...rect, left: rect.left - frame.left, top: rect.top - frame.top }] as const })), previous = new Map([...local].map(([child, rect]) => [child, { ...rect }]))
    constrain(box, frame, local, metrics, box.algorithm.type !== 'composite')
    const transform = (child: SmartArtProgramBox, desired: SmartArtRect) => {
      const old = bounds.get(child)!, sx = desired.width / old.width, sy = desired.height / old.height
      for (const target of [child, ...descendants(child)]) { const current = bounds.get(target)!; bounds.set(target, { ...current, left: desired.left + (current.left - old.left) * sx, top: desired.top + (current.top - old.top) * sy, width: positive(current.width * sx), height: positive(current.height * sy) }) }
    }
    if (box.algorithm.type === 'composite') for (const child of nested) {
      const requested = local.get(child)!, old = previous.get(child)!
      if (Math.max(Math.abs(requested.left - old.left), Math.abs(requested.top - old.top), Math.abs(requested.width - old.width), Math.abs(requested.height - old.height)) > .0001) {
        const before = { ...bounds.get(child)! }, desired = { ...requested, left: requested.left + frame.left, top: requested.top + frame.top }
        transform(child, desired)
        // moveWith is a placement dependency; attached accents/text retain
        // their local offset when the named layout node is repositioned.
        const dx = desired.left - before.left, dy = desired.top - before.top
        if (dx || dy) for (const dependent of nested) if (dependent.moveWith === child.name && dependent !== child && dependent.point.id === child.point.id && !descendants(child).includes(dependent)) {
          const current = bounds.get(dependent)!; transform(dependent, { ...current, left: current.left + dx, top: current.top + dy })
        }
      }
    }
    for (const child of box.children) refine(child)
  }
  refine(root)
  return { bounds, metrics }
}
function findPoint(box: SmartArtProgramBox, id: string): SmartArtProgramBox['point'] | undefined { if (box.point.id === id) return box.point; for (const child of box.children) { const point = findPoint(child, id); if (point) return point }; return undefined }
