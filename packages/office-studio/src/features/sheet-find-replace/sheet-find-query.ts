import type { OfficeComputeClient } from '../../compute/client.ts'
import { ComputeError } from '../../compute/errors.ts'
import { COMPUTE_LIMITS } from '../../compute/protocol.ts'
import { writeUtf16LE } from '../../compute/utf16-le.ts'
import type { ValidationListQueryTask } from '../../compute/validation-list-query-protocol.ts'
import { readValidationListQueryOutput } from '../../compute/validation-list-query-results.ts'
import {
  compareSheetFindMatches, findCandidateMatch, foldSheetFindText, readSheetFindCandidates, sheetFindMatch,
  iterateSheetReplacePatches, type SheetFindReplacePatch,
  type OrderedSheetFindMatch, type SheetFindCandidate, type SheetFindMatch, type SheetFindRequest,
} from './sheet-find-replace.ts'

const chunkCells = 2048
const chunkUnits = 512 * 1024
const smallTextUnits = 65_536
const maxResultRows = Math.floor(COMPUTE_LIMITS.defaultMemoryBudget / 128)

export interface SheetFindProgress { phase: 'scanning' | 'ordering'; examined: number }
export interface SheetFindComputeContext {
  compute(): Pick<OfficeComputeClient, 'submit'>
  unitId: string
  baseRevision: number
  signal: AbortSignal
  assertCurrent?(): void
  onProgress?(progress: SheetFindProgress): void
}

interface FindBatch {
  cells: SheetFindCandidate[]
  visited: number
  units: number
  fields: number
  done: boolean
}

function check(context: SheetFindComputeContext): void {
  if (context.signal.aborted) throw new ComputeError('COMPUTE_CANCELLED', '查找已取消')
  context.assertCurrent?.()
}

async function yieldFind(context: SheetFindComputeContext): Promise<void> {
  check(context)
  await new Promise<void>(resolve => setTimeout(resolve, 0))
  check(context)
}

function readBatch(source: Iterator<SheetFindCandidate | undefined>, context: SheetFindComputeContext): FindBatch {
  const batch: FindBatch = { cells: [], visited: 0, units: 0, fields: 0, done: false }
  const deadline = performance.now() + 8
  while (batch.visited < chunkCells && batch.units < chunkUnits) {
    if (batch.visited % 32 === 0) {
      check(context)
      if (batch.visited && performance.now() >= deadline) return batch
    }
    const item = source.next()
    if (item.done) { batch.done = true; return batch }
    batch.visited++
    const cell = item.value
    if (!cell?.raw && !cell?.visible) continue
    batch.cells.push(cell)
    batch.units += cell.raw.length + (cell.visible?.length ?? 0)
    batch.fields += Number(!!cell.raw) + Number(!!cell.visible)
  }
  return batch
}

async function writeString(value: string, bytes: Uint8Array, offset: number, context: SheetFindComputeContext): Promise<void> {
  for (let start = 0; start < value.length; start += 32_768) {
    writeUtf16LE(value, bytes, offset, start, Math.min(start + 32_768, value.length))
    if (start + 32_768 < value.length) await yieldFind(context)
  }
}

async function queryBatch(batch: FindBatch, text: string, request: SheetFindRequest,
  context: SheetFindComputeContext): Promise<OrderedSheetFindMatch[]> {
  if (!batch.fields) return []
  if (batch.units > COMPUTE_LIMITS.maxElements || text.length > COMPUTE_LIMITS.maxElements) {
    throw new ComputeError('COMPUTE_MEMORY_LIMIT', '查找文本超出查询预算')
  }
  const offsets = new Uint32Array(batch.fields + 1), fields = new Uint32Array(batch.fields)
  const textBytes = new Uint8Array(batch.units * 2), queryBytes = new Uint8Array(text.length * 2)
  let offset = 0, field = 0
  for (let index = 0; index < batch.cells.length; index++) {
    const cell = batch.cells[index]!
    for (const [value, raw] of [[cell.raw, 1], [cell.visible, 0]] as const) {
      if (!value) continue
      if (value.length > 32_768) await writeString(value, textBytes, offset, context)
      else writeUtf16LE(value, textBytes, offset)
      offset += value.length * 2
      fields[field] = index * 2 + raw
      offsets[++field] = offset
    }
    if ((index + 1) % 512 === 0) await yieldFind(context)
  }
  await writeString(text, queryBytes, 0, context)
  check(context)
  const task: ValidationListQueryTask = { kind: 'validationListQuery', offsets, textBytes, queryBytes,
    params: { rowCount: batch.fields, textByteLength: textBytes.length, queryByteLength: queryBytes.length,
      start: 0, count: batch.fields, wholeCell: request.query.wholeCell } }
  const job = context.compute().submit(task, { documentId: context.unitId, modelRevision: context.baseRevision,
    signal: context.signal, ownership: 'transfer', priority: 'interactive' })
  const result = await job.promise
  check(context)
  const output = readValidationListQueryOutput(result.output, task.params)
  if (!output || output.total !== output.indices.length || result.documentId !== context.unitId
    || result.modelRevision !== context.baseRevision) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '查找结果不属于当前单元格批次')
  const flags = new Uint8Array(batch.cells.length)
  let previous = -1
  for (const index of output.indices) {
    const field = fields[index]
    if (field === undefined || index <= previous) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '查找返回了无效的匹配索引')
    const row = field >>> 1
    flags[row] = flags[row]! | (field & 1 ? 1 : 2)
    previous = index
  }
  return batch.cells.flatMap((cell, index) => flags[index] ? [sheetFindMatch(cell, !!(flags[index]! & 1), request.query.findBy)] : [])
}

async function orderMatches(runs: OrderedSheetFindMatch[][], compare: (a: OrderedSheetFindMatch, b: OrderedSheetFindMatch) => number,
  context: SheetFindComputeContext): Promise<SheetFindMatch[]> {
  while (runs.length > 1) {
    const merged: OrderedSheetFindMatch[][] = []
    for (let size = 0; size < runs.length; size += 2) {
      const left = runs[size]!, right = runs[size + 1]
      if (!right) { merged.push(left); continue }
      const next: OrderedSheetFindMatch[] = []
      let i = 0, j = 0
      while (i < left.length || j < right.length) {
        next.push(j === right.length || i < left.length && compare(left[i]!, right[j]!) <= 0 ? left[i++]! : right[j++]!)
        if (next.length % chunkCells === 0) await yieldFind(context)
      }
      merged.push(next)
    }
    runs = merged
  }
  check(context)
  const ordered = runs[0] ?? [], matches: SheetFindMatch[] = []
  for (const match of ordered) {
    matches.push(match.target)
    if (matches.length % chunkCells === 0) await yieldFind(context)
  }
  return matches
}

async function runFind(source: Iterator<SheetFindCandidate | undefined>, first: FindBatch, text: string,
  request: SheetFindRequest, context: SheetFindComputeContext): Promise<SheetFindMatch[]> {
  const runs: OrderedSheetFindMatch[][] = []
  const compare = (a: OrderedSheetFindMatch, b: OrderedSheetFindMatch) => compareSheetFindMatches(a, b, request.query.direction)
  let examined = 0, retained = 0, batch = first
  while (true) {
    await yieldFind(context)
    const found = await queryBatch(batch, text, request, context)
    retained += found.length
    if (retained > maxResultRows) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '查找结果超出内存预算')
    if (found.length) runs.push(found.sort(compare))
    examined += batch.visited
    context.onProgress?.({ phase: 'scanning', examined })
    check(context)
    if (batch.done) break
    batch = readBatch(source, context)
  }
  context.onProgress?.({ phase: 'ordering', examined })
  return orderMatches(runs, compare, context)
}

/** Small sources finish synchronously. Large sources transfer only the current
 * text block and publish the complete ordered matches after all blocks finish. */
export function querySheetFindMatches(request: SheetFindRequest, context: SheetFindComputeContext): SheetFindMatch[] | Promise<SheetFindMatch[]> {
  const text = foldSheetFindText(request.query.text, request.query.caseSensitive)
  if (!text) return []
  const source = readSheetFindCandidates(request), first = readBatch(source, context)
  if (!first.done || Math.max(first.units, text.length) >= smallTextUnits) return runFind(source, first, text, request, context)
  const matches = first.cells.flatMap(cell => {
    const match = findCandidateMatch(cell, text, request.query)
    return match ? [match] : []
  })
  return matches.sort((a, b) => compareSheetFindMatches(a, b, request.query.direction)).map(match => match.target)
}

export async function prepareSheetFindReplacements(request: SheetFindRequest, matches: readonly SheetFindMatch[], replaceAll: boolean,
  selectedIndex: number, context: Pick<SheetFindComputeContext, 'signal' | 'assertCurrent'> & {
    onProgress?(examined: number, replacements: number): void
  }): Promise<SheetFindReplacePatch[]> {
  const current = (): void => {
    if (context.signal.aborted) throw new ComputeError('COMPUTE_CANCELLED', '替换已取消')
    context.assertCurrent?.()
  }
  const patches: SheetFindReplacePatch[] = []
  let examined = 0, deadline = performance.now() + 8
  for (const patch of iterateSheetReplacePatches(request.sheets, matches, request.query, replaceAll, selectedIndex)) {
    if (patch) patches.push(patch)
    examined++
    if (examined % 32 === 0) {
      current()
      if (examined % chunkCells === 0 || performance.now() >= deadline) {
        context.onProgress?.(examined, patches.length)
        await new Promise<void>(resolve => setTimeout(resolve, 0))
        current()
        deadline = performance.now() + 8
      }
    }
  }
  current()
  context.onProgress?.(examined, patches.length)
  return patches
}
