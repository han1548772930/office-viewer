import type { IWorkbookCalculationSettings } from '../../domain/workbook-calculation.ts'
import type { FormulaCustomResult } from './formula-custom-runtime.ts'
import { isFormulaError, type FormulaArrayResult, type FormulaValue } from './formula-types.ts'
export class FormulaIterationPending extends Error {
  constructor() { super('Circular formula iteration is pending'); this.name = 'FormulaIterationPending' }
}

/** Traverses observed value reads and returns circular groups in precedent order. */
export function formulaStronglyConnectedGroups(edges: ReadonlyMap<string, ReadonlySet<string>>): string[][] {
  const visited = new Set<string>(), ordered: string[] = [], reverse = new Map<string, Set<string>>()
  const nodes = new Set<string>(edges.keys())
  for (const [owner, targets] of edges) for (const target of targets) {
    nodes.add(target); const dependents = reverse.get(target) ?? new Set<string>(); dependents.add(owner); reverse.set(target, dependents)
  }
  for (const node of nodes) {
    if (visited.has(node)) continue
    visited.add(node)
    const stack: Array<{ node: string; targets: Iterator<string> }> = [{ node, targets: (edges.get(node) ?? []).values() }]
    while (stack.length) {
      const current = stack.at(-1)!, next = current.targets.next()
      if (next.done) { ordered.push(current.node); stack.pop(); continue }
      if (!visited.has(next.value)) { visited.add(next.value); stack.push({ node: next.value, targets: (edges.get(next.value) ?? []).values() }) }
    }
  }
  visited.clear()
  const groups: string[][] = []
  for (let index = ordered.length - 1; index >= 0; index--) {
    const node = ordered[index]!
    if (visited.has(node)) continue
    const group: string[] = [], stack = [node]; visited.add(node)
    while (stack.length) {
      const current = stack.pop()!; group.push(current)
      for (const target of reverse.get(current) ?? []) if (!visited.has(target)) { visited.add(target); stack.push(target) }
    }
    if (group.length > 1 || edges.get(group[0]!)?.has(group[0]!)) groups.push(group)
  }
  // The input edges point from formulas to precedents, so the second pass visits dependents first.
  return groups.reverse()
}
const array = (value: FormulaCustomResult): FormulaArrayResult | undefined => value !== null && typeof value === 'object' && value.kind === 'array' ? value : undefined
function sameScalar(first: FormulaValue, second: FormulaValue, maxChange: number): boolean {
  if (typeof first === 'number' && typeof second === 'number') return Number.isFinite(first) && Number.isFinite(second) && Math.abs(first - second) <= maxChange
  if (isFormulaError(first) || isFormulaError(second)) return isFormulaError(first) && isFormulaError(second) && first.code === second.code
  return first === second
}
export function formulaIterationConverged(first: FormulaCustomResult, second: FormulaCustomResult, maxChange: number): boolean {
  const left = array(first), right = array(second)
  if (!left && !right) return sameScalar(first as FormulaValue, second as FormulaValue, maxChange)
  return Boolean(left && right && left.rows === right.rows && left.columns === right.columns
    && left.values.every((value, index) => sameScalar(value, right.values[index]!, maxChange)))
}
export interface FormulaIterationHost {
  seed(key: string): FormulaCustomResult
  read(key: string): FormulaCustomResult | undefined
  write(key: string, value: FormulaCustomResult): void
  evaluate(key: string): void
  invalidateDependents(keys: ReadonlySet<string>): void
  preserve(key: string): void
  completed(keys: readonly string[], iterations: number, converged?: boolean): void
  order(key: string): number
}
interface Group { id: string; keys: string[]; members: Set<string>; index: number; before: Map<string, FormulaCustomResult>; iterations: number }
/** A resumable Gauss-Seidel pass over actual strongly connected components.
 * A continuation retries the same cell; only completed evaluations consume
 * iteration budget or advance the public cycle index. */
export class FormulaIterationController {
  private readonly edges = new Map<string, Set<string>>()
  private readonly pendingKeys = new Set<string>()
  private readonly values = new Map<string, FormulaCustomResult>()
  private readonly visits = new Map<string, number>()
  private readonly completed = new Set<string>()
  private queue: Group[] = []
  private current: Group | undefined
  private planDirty = false
  private cycle = 0
  private readonly settings: IWorkbookCalculationSettings;
  private readonly host: FormulaIterationHost;
  constructor(settings: IWorkbookCalculationSettings, host: FormulaIterationHost) {
    this.settings = settings; this.host = host;
    }
  get cycleIndex(): number { return this.cycle }
  get pending(): boolean { return this.planDirty || Boolean(this.current) || this.queue.length > 0 }
  get solving(): boolean { return Boolean(this.current) }
  begin(key: string): void { this.edges.set(key, new Set()) }
  read(owner: string | undefined, target: string): void {
    if (owner === undefined || owner.includes('!@')) return
    const targets = this.edges.get(owner) ?? new Set<string>(); targets.add(target); this.edges.set(owner, targets)
    if (this.current && !this.current.members.has(owner) && this.current.members.has(target)) {
      this.pendingKeys.add(owner); this.pendingKeys.add(target); this.planDirty = true
    }
  }
  circular(keys: readonly string[]): FormulaValue {
    for (const key of keys) this.pendingKeys.add(key)
    this.planDirty = true
    const key = keys[0]!, previous = this.values.get(key)
    const value = previous === undefined ? this.host.seed(key) : previous
    const block = array(value)
    return block ? block.values[0]! : value as FormulaValue
  }
  value(key: string): FormulaCustomResult | undefined { return this.values.get(key) }
  *dependents(keys: ReadonlySet<string>): Iterable<string> {
    const reverse = new Map<string, Set<string>>()
    for (const [owner, targets] of this.edges) for (const target of targets) {
      const sources = reverse.get(target) ?? new Set<string>(); sources.add(owner); reverse.set(target, sources)
    }
    const visited = new Set(keys), stack = [...keys]
    while (stack.length) {
      const key = stack.pop()!
      for (const owner of reverse.get(key) ?? []) if (!visited.has(owner)) { visited.add(owner); stack.push(owner); yield owner }
    }
  }
  private rebuild(): void {
    const previous = this.current ? [...this.queue, this.current] : this.queue
    const activeKeys = new Set([...this.pendingKeys, ...previous.flatMap(group => group.keys)])
    this.pendingKeys.clear(); this.planDirty = false; this.current = undefined; this.queue = []
    for (const keys of formulaStronglyConnectedGroups(this.edges)) {
      if (!keys.some(key => activeKeys.has(key))) continue
      keys.sort((first, second) => this.host.order(first) - this.host.order(second))
      const id = keys.join('\u0000')
      if (this.completed.has(id)) continue
      const members = new Set(keys)
      for (const key of keys) {
        if (!this.values.has(key)) this.values.set(key, this.host.seed(key))
        this.host.write(key, this.values.get(key)!)
      }
      this.host.invalidateDependents(members)
      if (!this.settings.iterativeCalculation) {
        for (const key of keys) this.host.preserve(key)
        this.host.completed(keys, 0); this.completed.add(id); continue
      }
      this.queue.push({ id, keys, members, index: 0, before: new Map(), iterations: 0 })
    }
  }
  step(cellBudget: number): boolean {
    let work = 0
    while (work < cellBudget) {
      if (this.planDirty) this.rebuild()
      this.current ??= this.queue.shift()
      const group = this.current
      if (!group) return true
      if (group.index === 0) {
        group.before = new Map(group.keys.map(key => [key, this.values.get(key)!]))
        this.host.invalidateDependents(group.members)
      }
      const key = group.keys[group.index]!, visits = this.visits.get(key) ?? 0
      if (visits < this.settings.maxIterations) {
        this.cycle = visits
        this.host.evaluate(key)
        const value = this.host.read(key)
        if (value !== undefined) this.values.set(key, value)
        this.visits.set(key, visits + 1)
      }
      group.index++; work++
      if (this.planDirty) continue
      if (group.index !== group.keys.length) continue
      group.iterations++
      const converged = group.keys.every(key => formulaIterationConverged(group.before.get(key)!, this.values.get(key)!, this.settings.maxChange))
      const exhausted = group.keys.every(key => (this.visits.get(key) ?? 0) >= this.settings.maxIterations)
      if (converged || exhausted) {
        const maxVisits = group.keys.reduce((maximum, key) => Math.max(maximum, this.visits.get(key) ?? 0), 0)
        this.host.completed(group.keys, maxVisits, converged)
        this.completed.add(group.id); this.current = undefined
        this.host.invalidateDependents(group.members)
      } else group.index = 0
    }
    return !this.pending
  }
}
