import type { CellRange } from '../../domain/model.ts'
import { formulaSpillRangesIntersect } from './formula-spill.ts'

interface SheetReads { ranges: CellRange[]; cells: Set<number>; lastRange?: CellRange }
const contains = (outer: CellRange, inner: CellRange) => outer.startRow <= inner.startRow && outer.endRow >= inner.endRow
  && outer.startCol <= inner.startCol && outer.endCol >= inner.endCol
const pointKey = (row: number, column: number) => row * 16_384 + column

/** Keeps each formula's direct reads and actual formula dependencies. Completed
 * reads remain available when a later dynamic array covers an earlier blank.
 * Speculative spill probes never become their caller's dependencies. */
export class FormulaReadObserver {
  private readonly owners = new Map<string, Map<string, SheetReads>>()
  private readonly dependencies = new Map<string, Set<string>>()

  begin(owner: string): void { this.discard(owner) }
  discard(owner: string): void { this.owners.delete(owner); this.dependencies.delete(owner) }
  dependency(owner: string | undefined, target: string): void {
    if (owner === undefined) return
    const targets = this.dependencies.get(owner) ?? new Set<string>()
    targets.add(target); this.dependencies.set(owner, targets)
  }
  *readRanges(owner: string): Iterable<{ sheetId: string; range: CellRange }> {
    for (const [sheetId, reads] of this.owners.get(owner) ?? []) {
      for (const range of reads.ranges) yield { sheetId, range: { ...range } }
      for (const point of reads.cells) {
        const row = Math.floor(point / 16_384), column = point % 16_384
        yield { sheetId, range: { startRow: row, endRow: row, startCol: column, endCol: column } }
      }
    }
  }
  formulaTargets(owner: string): Iterable<string> { return this.dependencies.get(owner) ?? [] }

  observe(active: readonly string[], sheetId: string, range: CellRange): void {
    const owner = active.at(-1)
    if (owner === undefined) return
    let sheets = this.owners.get(owner)
    if (!sheets) { sheets = new Map(); this.owners.set(owner, sheets) }
    let reads = sheets.get(sheetId)
    if (!reads) { reads = { ranges: [], cells: new Set() }; sheets.set(sheetId, reads) }
    if (reads.lastRange && contains(reads.lastRange, range)) return
    const covering = reads.ranges.find(previous => contains(previous, range))
    if (covering) { reads.lastRange = covering; return }
    if (range.startRow === range.endRow && range.startCol === range.endCol) {
      reads.cells.add(pointKey(range.startRow, range.startCol)); return
    }
    reads.ranges = reads.ranges.filter(previous => !contains(range, previous))
    reads.ranges.push({ ...range }); reads.lastRange = range
    for (const point of reads.cells) {
      const row = Math.floor(point / 16_384), column = point % 16_384
      if (row >= range.startRow && row <= range.endRow && column >= range.startCol && column <= range.endCol) reads.cells.delete(point)
    }
  }

  private readsIntersect(owner: string, sheetId: string, footprint: CellRange): boolean {
    const reads = this.owners.get(owner)?.get(sheetId)
    if (!reads) return false
    if (reads.ranges.some(range => formulaSpillRangesIntersect(range, footprint))) return true
    for (const point of reads.cells) {
      const row = Math.floor(point / 16_384), column = point % 16_384
      if (row >= footprint.startRow && row <= footprint.endRow && column >= footprint.startCol && column <= footprint.endCol) return true
    }
    return false
  }

  /** All formula owners on actual dependency paths that read this footprint. */
  intersectionOwners(owner: string, sheetId: string, footprint: CellRange): string[] {
    const visited = new Set<string>(), parents = new Map<string, Set<string>>(), matching: string[] = [], queue = [owner]
    while (queue.length) {
      const current = queue.pop()!
      if (visited.has(current)) continue
      visited.add(current)
      if (this.readsIntersect(current, sheetId, footprint)) matching.push(current)
      for (const target of this.dependencies.get(current) ?? []) {
        const sources = parents.get(target) ?? new Set<string>(); sources.add(current); parents.set(target, sources)
        if (!visited.has(target)) queue.push(target)
      }
    }
    const result = new Set<string>()
    while (matching.length) {
      const current = matching.pop()!
      if (result.has(current)) continue
      result.add(current)
      for (const source of parents.get(current) ?? []) matching.push(source)
    }
    return [...result]
  }

  intersects(owner: string, sheetId: string, footprint: CellRange): boolean {
    return this.intersectionOwners(owner, sheetId, footprint).length > 0
  }
}

/** A prospective spill candidate depends on a caller that is still evaluating.
 * Defer that candidate until normal workbook order can resolve the caller. */
export class FormulaSpillProbeDeferred extends Error {
  constructor() { super('Prospective spill candidate depends on an active caller'); this.name = 'FormulaSpillProbeDeferred' }
}
