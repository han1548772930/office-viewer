import type { WasmTaskControl, BoundaryCopyStats } from '../platform/wasm/task-protocol.ts'
import { readBoundaryCopyStats, requireIndependentOutput, requireMatchingWasmResult } from '../platform/wasm/task-protocol.ts'
import { ComputeError } from './errors.ts'
import { isRecord } from './protocol.ts'
import type { LoadedComputeWasm } from './wasm.worker.ts'
import type { SheetClipboardSnapshot } from '../features/sheet-workbench/sheet-clipboard-types.ts'
import { sheetClipboardNativeMetadataCells } from '../features/sheet-workbench/sheet-cell-metadata-clipboard.ts'
import { normalizeNativeCellMetadataBinding, normalizeNativeCellMetadataCatalog,
  type NativeCellMetadataBinding, type NativeCellMetadataSource } from '../features/formula/native-cell-metadata.ts'

function invalid(): never { throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '原生单元格元数据投影的来源或索引无效') }
function indexMap(value: unknown, expected: ReadonlySet<number>): Map<number, number> {
  if (!Array.isArray(value) || value.length !== expected.size) return invalid()
  const mapping = new Map<number, number>()
  for (const pair of value) {
    if (!Array.isArray(pair) || pair.length !== 2 || !Number.isSafeInteger(pair[0]) || !expected.has(pair[0])
      || mapping.has(pair[0]) || !Number.isSafeInteger(pair[1]) || pair[1] < 1 || pair[1] > 0xffff_ffff) return invalid()
    mapping.set(pair[0], pair[1])
  }
  return mapping
}

/** All XML and dependency indexing lives in Rust. The surrounding Worker owns
 * input/output buffers and checks cancellation between independent sources. */
export async function projectSheetClipboardCellMetadata(loaded: LoadedComputeWasm, snapshot: SheetClipboardSnapshot,
  context: WasmTaskControl, boundary: BoundaryCopyStats, workingAllowance: number,
  check: () => void, yieldWorker: () => Promise<void>): Promise<{ kernels: number; jsonConversions: number }> {
  const catalog = normalizeNativeCellMetadataCatalog(snapshot.nativeCellMetadata)
  if (!catalog) return { kernels: 0, jsonConversions: 0 }
  if (!Number.isSafeInteger(workingAllowance) || workingAllowance < 1) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '元数据投影没有剩余的范围任务内存预算')
  const projectionContext: WasmTaskControl = { ...context, budget: { ...context.budget, maxWorkingBytes: workingAllowance } }
  const cells = [...sheetClipboardNativeMetadataCells(snapshot)]
  // Projection can produce an ID that belongs to a later original source. Keep
  // bindings from the captured clipboard so remapped cells never enter that
  // later source's projection a second time.
  const originalBindings = new Map(cells.map(cell => [cell,
    normalizeNativeCellMetadataBinding(cell.metadata?.nativeCellMetadata)] as const))
  const output = new Map<string, NativeCellMetadataSource>(), retained = new Set<string>()
  let kernels = 0, jsonConversions = 0
  for (const source of catalog.sources) {
    check()
    const bindings = new Map<string, NativeCellMetadataBinding>(), cellIndices = new Set<number>(), valueIndices = new Set<number>()
    for (const binding of originalBindings.values()) {
      if (binding?.sourceId !== source.id) continue
      bindings.set(`${binding.cellIndex ?? ''}:${binding.valueIndex ?? ''}`, binding)
      if (binding.cellIndex !== undefined) cellIndices.add(binding.cellIndex)
      if (binding.valueIndex !== undefined) valueIndices.add(binding.valueIndex)
    }
    if (!bindings.size) continue
    const text = JSON.stringify({ catalog: { version: 1, sources: [source] }, bindings: [...bindings.values()] })
    if (text.length * 2 > workingAllowance) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '元数据投影的 JSON 输入超过剩余任务预算')
    const input = new TextEncoder().encode(text)
    if (input.byteLength > context.budget.maxInputBytes || input.byteLength * 4 > workingAllowance) {
      throw new ComputeError('COMPUTE_MEMORY_LIMIT', '元数据投影的 UTF-8 输入超过剩余任务预算')
    }
    check()
    const owner = loaded.module.project_sheet_cell_metadata(input, { context: projectionContext, bindingCount: bindings.size, inputBytes: input.byteLength })
    if (!owner || !['copy_bytes', 'metadata', 'free'].every(key => typeof (owner as unknown as Record<string, unknown>)[key] === 'function')) invalid()
    kernels++; jsonConversions += 2
    try {
      const bytes = owner.copy_bytes()
      requireIndependentOutput(bytes, loaded.memory)
      const metadata = requireMatchingWasmResult(owner.metadata(), projectionContext)
      const copies = readBoundaryCopyStats(metadata.transfer)
      if (metadata.bytes !== bytes.byteLength || bytes.byteLength > context.budget.maxOutputBytes) invalid()
      const value: unknown = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(bytes))
      if (!isRecord(value) || !Array.isArray(value.mappings) || value.mappings.length !== 1
        || !isRecord(value.mappings[0]) || !Array.isArray(value.retainedSources)
        || value.retainedSources.length > 1 || value.retainedSources.some(id => id !== source.id)) invalid()
      const projected = normalizeNativeCellMetadataCatalog(value.catalog)
      const mapping = value.mappings[0]
      if (!projected || projected.sources.length !== 1 || mapping.sourceId !== source.id
        || mapping.targetSourceId !== projected.sources[0]!.id) invalid()
      const cm = indexMap(mapping.cellIndices, cellIndices), vm = indexMap(mapping.valueIndices, valueIndices)
      if (value.retainedSources.length) {
        if (projected.sources[0]!.id !== source.id || JSON.stringify(projected.sources[0]) !== JSON.stringify(source)) invalid()
        retained.add(source.id)
      }
      const next = projected.sources[0]!
      const existing = output.get(next.id)
      if (existing && JSON.stringify(existing) !== JSON.stringify(next)) invalid()
      output.set(next.id, next)
      for (const [cell, previous] of originalBindings) {
        if (previous?.sourceId !== source.id) continue
        const cellIndex = previous.cellIndex === undefined ? undefined : cm.get(previous.cellIndex)
        const valueIndex = previous.valueIndex === undefined ? undefined : vm.get(previous.valueIndex)
        if (previous.cellIndex !== undefined && cellIndex === undefined || previous.valueIndex !== undefined && valueIndex === undefined) invalid()
        cell.metadata = { ...cell.metadata, nativeCellMetadata: { version: 1, sourceId: next.id,
          ...(cellIndex === undefined ? {} : { cellIndex }), ...(valueIndex === undefined ? {} : { valueIndex }) } }
        const unresolved = cell.metadata.unresolvedNativeFormula
        if (isRecord(unresolved) && previous.cellIndex !== undefined && unresolved.cellMetadataIndex === previous.cellIndex) {
          cell.metadata.unresolvedNativeFormula = { ...unresolved, cellMetadataIndex: cellIndex }
        }
        const raw = cell.metadata.source
        if (isRecord(raw) && isRecord(raw.nativeFormula) && previous.cellIndex !== undefined
          && raw.nativeFormula.cellMetadataIndex === previous.cellIndex) {
          cell.metadata.source = { ...raw, nativeFormula: { ...raw.nativeFormula, cellMetadataIndex: cellIndex } }
        }
      }
      for (const key of Object.keys(boundary) as Array<keyof BoundaryCopyStats>) boundary[key] += copies[key]
    } finally { owner.free() }
    await yieldWorker()
  }
  snapshot.nativeCellMetadata = normalizeNativeCellMetadataCatalog({ version: 1, sources: [...output.values()] })
  snapshot.nativeCellMetadataRetainedSources = [...retained]
  return { kernels, jsonConversions }
}
