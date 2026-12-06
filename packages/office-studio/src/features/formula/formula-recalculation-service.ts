import type { WorkbookModel } from '../../domain/model.ts'
import { OfficeComputeClient, type ComputeClientOptions, type ComputeJob } from '../../compute/client.ts'
import { ComputeError } from '../../compute/errors.ts'
import type { ComputeMetrics, ComputeProgress } from '../../compute/protocol.ts'
import { decodeFormulaWorkbook, encodeFormulaWorkbook, yieldFormulaHost } from '../../compute/formula-workbook-codec.ts'
import { readFormulaCandidateDetails } from '../../compute/formula-candidate-details.ts'
import { formulaWorkbookByteLength } from '../../compute/formula-workbook-protocol.ts'
import type { WasmTaskControl } from '../../platform/wasm/task-protocol.ts'
import { DEFAULT_WASM_TASK_BUDGET } from '../../platform/wasm/task-protocol.ts'
import type { FormulaCellAddress, FormulaRecalculationResult } from './formula-types.ts'
import type { FormulaCustomFunctionSnapshot } from './formula-custom-functions.ts'
import { defaultFormulaCalculatedCellBudget } from '../../compute/formula-memory-budget.ts'
import { createWorkbookFormulaClock, setWorkbookFormulaClock } from './workbook-formula-clock.ts'

export interface FormulaRecalculationServiceOptions extends ComputeClientOptions { maxCalculatedCells?: number }
export interface SubmitFormulaRecalculationOptions {
  documentId: string
  modelRevision: number
  userId?: string
  previous?: WorkbookModel
  now?: Date
  randomSeed?: number
  numberFormatLocale?: string
  maxCalculatedCells?: number
  signal?: AbortSignal
  timeoutMs?: number
  onProgress?: (progress: ComputeProgress) => void
  customFunctions?: FormulaCustomFunctionSnapshot
  initialCalculation?: 'forced' | 'whenEmpty'
}
export interface FormulaRecalculationCandidate extends FormulaRecalculationResult {
  control: WasmTaskControl
  requestId: string
  documentId: string
  modelRevision: number
  engineVersion: string
  metrics: ComputeMetrics & { kernelCount: number; envelopeJsonConversions: number; codecEncodedBytes: number; codecDecodedBytes: number }
}
interface Preparation { controller: AbortController; job?: ComputeJob; revision: number; workerFactoryGeneration: number }
/** Produces an isolated candidate. The command host checks its control and
 * current history/revision immediately before publishing it atomically. */
export class FormulaRecalculationService {
  private readonly compute: OfficeComputeClient
  private readonly memoryBudget: number
  private readonly maxCalculatedCells?: number
  private readonly preparations = new Map<string, Preparation>()
  private readonly revisions = new Map<string, number>()
  private readonly latestRequests = new Map<string, string>()
  private disposed = false
  /** A supplied factory transfers one independently disposable compute owner
   * to this service, while preserving the existing formula/budget protocol. */
  constructor(options: FormulaRecalculationServiceOptions = {}, createComputeClient?: (options: ComputeClientOptions) => OfficeComputeClient) {
    this.memoryBudget = options.memoryBudgetBytes ?? DEFAULT_WASM_TASK_BUDGET.maxWorkingBytes
    this.maxCalculatedCells = options.maxCalculatedCells
    const computeOptions = { ...options, memoryBudgetBytes: this.memoryBudget }
    this.compute = createComputeClient ? createComputeClient(computeOptions) : new OfficeComputeClient(computeOptions)
  }
  setRevision(documentId: string, revision: number): void {
    if (typeof documentId !== 'string' || !documentId.trim() || !Number.isSafeInteger(revision) || revision < 0) throw new ComputeError('COMPUTE_INVALID_INPUT', '公式文档标识或版本无效')
    this.compute.setDocumentRevision(documentId, revision)
    const current = this.preparations.get(documentId)
    if (current && current.revision !== revision) { current.controller.abort(); current.job?.cancel() }
    this.revisions.set(documentId, revision)
  }
  setDocumentRevision(documentId: string, revision: number): void { this.setRevision(documentId, revision) }
  isCurrent(candidate: Pick<FormulaRecalculationCandidate, 'documentId' | 'modelRevision'> & { requestId?: string }): boolean {
    return !this.disposed && this.revisions.get(candidate.documentId) === candidate.modelRevision
      && this.compute.isCurrent(candidate)
      && (candidate.requestId === undefined || this.latestRequests.get(candidate.documentId) === candidate.requestId)
  }
  cancel(documentId?: string): void {
    if (documentId === undefined) this.latestRequests.clear()
    else this.latestRequests.delete(documentId)
    for (const [id, preparation] of this.preparations) if (documentId === undefined || id === documentId) {
      preparation.controller.abort(); preparation.job?.cancel()
    }
  }
  forgetDocument(documentId: string): void { this.cancel(documentId); this.revisions.delete(documentId); this.compute.forgetDocument(documentId) }
  dispose(): void { if (this.disposed) return; this.disposed = true; this.cancel(); this.compute.dispose(); this.revisions.clear() }

  async recalculate(workbook: WorkbookModel, options: SubmitFormulaRecalculationOptions): Promise<FormulaRecalculationCandidate> {
    if (this.disposed) throw new ComputeError('COMPUTE_DISPOSED', '公式计算服务已释放')
    const started = performance.now()
    this.setRevision(options.documentId, options.modelRevision)
    this.cancel(options.documentId)
    const preparation: Preparation = { controller: new AbortController(), revision: options.modelRevision,
      workerFactoryGeneration: this.compute.workerFactoryGeneration }
    this.preparations.set(options.documentId, preparation)
    const abort = () => { preparation.controller.abort(); preparation.job?.cancel() }
    const registration = options.customFunctions?.onInvalidated(abort)
    if (options.signal?.aborted) abort()
    options.signal?.addEventListener('abort', abort, { once: true })
    const check = () => {
      options.customFunctions?.assertCurrent()
      if (preparation.workerFactoryGeneration !== this.compute.workerFactoryGeneration) throw new ComputeError('COMPUTE_STALE_RESULT', '公式计算的 Worker 服务已替换或卸载')
      if (!this.isCurrent({ documentId: options.documentId, modelRevision: options.modelRevision })) throw new ComputeError('COMPUTE_STALE_RESULT', '公式候选对应的工作簿版本已失效')
      if (preparation.controller.signal.aborted || this.preparations.get(options.documentId) !== preparation) throw new ComputeError('COMPUTE_CANCELLED', '公式计算已取消')
    }
    try {
      if (workbook.id && workbook.id !== options.documentId || options.previous?.id && options.previous.id !== options.documentId) throw new ComputeError('COMPUTE_INVALID_INPUT', '公式工作簿与任务标识不一致')
      check()
      const snapshot = await encodeFormulaWorkbook(workbook.id ? workbook : { ...workbook, id: options.documentId }, this.memoryBudget, check)
      const previous = options.previous ? await encodeFormulaWorkbook(options.previous.id ? options.previous : { ...options.previous, id: options.documentId }, this.memoryBudget, check) : undefined
      const codecEncodedBytes = formulaWorkbookByteLength(snapshot) + (previous ? formulaWorkbookByteLength(previous) : 0)
      const sourceCells = snapshot.values.length, previousCells = previous?.values.length ?? 0
      const now = options.now ?? new Date(), randomSeed = options.randomSeed ?? (Date.now() ^ Math.floor(Math.random() * 0x1_0000_0000)) >>> 0
      const maxCalculatedCells = options.maxCalculatedCells ?? this.maxCalculatedCells ?? defaultFormulaCalculatedCellBudget(snapshot, previous, this.memoryBudget)
      const customHost = options.customFunctions?.createHost(workbook, { userId: options.userId, now, randomSeed,
        numberFormatLocale: options.numberFormatLocale, maxCalculatedCells, maxBytes: this.memoryBudget, checkCurrent: check })
      preparation.job = this.compute.submit({ kind: 'formulaRecalculation', snapshot, ...(previous ? { previous } : {}), params: {
        sourceCells, previousCells, maxCalculatedCells, userId: options.userId ?? 'local-user',
        now: now.getTime(), randomSeed, ...(options.numberFormatLocale ? { numberFormatLocale: options.numberFormatLocale } : {}),
        ...(options.customFunctions ? { customFunctions: options.customFunctions.descriptors.map(entry => ({ ...entry })) } : {}),
        ...(options.initialCalculation ? { initialCalculation: options.initialCalculation } : {}),
      } }, { documentId: options.documentId, modelRevision: options.modelRevision, ownership: 'transfer', priority: 'interactive',
        signal: preparation.controller.signal, timeoutMs: options.timeoutMs ?? 120_000, onProgress: options.onProgress,
        ...(customHost ? { onFormulaFunction: (call, context) => customHost.invoke(call, context.signal) } : {}) })
      this.latestRequests.set(options.documentId, preparation.job.requestId)
      const result = await preparation.job.promise
      check()
      if (result.output.kind !== 'formulaRecalculation') throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式计算结果类型不匹配')
      const output = result.output, candidateWorkbook = await decodeFormulaWorkbook(output.snapshot, this.memoryBudget, check)
      if (candidateWorkbook.id !== options.documentId) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式候选工作簿标识不匹配')
      const details: unknown = JSON.parse(new TextDecoder('utf-8', { fatal: true }).decode(output.detailsBytes))
      check()
      const parsed = await readFormulaCandidateDetails(details, workbook, check)
      const recalculatedCells: FormulaCellAddress[] = []
      const seen = new Set<string>()
      for (let index = 0; index < output.calculatedPositions.length; index += 3) {
        const sheet = candidateWorkbook.sheets[output.calculatedPositions[index]!], row = output.calculatedPositions[index + 1]!, column = output.calculatedPositions[index + 2]!
        if (!sheet || row >= 1_048_576 || column >= 16_384 || !sheet.cells[`${row}:${column}`]) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式结果位置无效')
        const key = `${sheet.id}!${row}:${column}`
        if (seen.has(key)) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', '公式结果包含重复位置')
        seen.add(key)
        recalculatedCells.push({ sheetId: sheet.id, row, column })
        if (index % 1536 === 0) { await yieldFormulaHost(); check() }
      }
      check()
      setWorkbookFormulaClock(candidateWorkbook, createWorkbookFormulaClock(now.getTime(), randomSeed))
      return { control: result.context, requestId: result.requestId, documentId: result.documentId, modelRevision: result.modelRevision,
        engineVersion: result.engineVersion, workbook: candidateWorkbook, graph: parsed.graph, recalculatedCells, diagnostics: parsed.diagnostics,
        metrics: { ...result.metrics, totalMs: performance.now() - started, kernelCount: output.kernelCount,
          envelopeJsonConversions: output.envelopeJsonConversions + (previous ? 4 : 3), codecEncodedBytes,
          codecDecodedBytes: formulaWorkbookByteLength(output.snapshot) + output.detailsBytes.byteLength } }
    } finally {
      registration?.dispose()
      options.signal?.removeEventListener('abort', abort)
      if (this.preparations.get(options.documentId) === preparation) this.preparations.delete(options.documentId)
    }
  }
}
