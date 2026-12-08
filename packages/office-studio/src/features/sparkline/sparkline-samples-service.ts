import type { CellRange, SparklineSpec, WorkbookModel } from '../../domain/model.ts'
import type { ExcelSheetView } from '../../services/excelViewAdapter.ts'
import { OfficeComputeClient } from '../../compute/client.ts'
import { ComputeError } from '../../compute/errors.ts'
import type { ComputeMetrics } from '../../compute/protocol.ts'
import type { SparklineSamplesParams, SparklineSamplesSeries, SparklineSamplesTask } from '../../compute/sparkline-samples-protocol.ts'
import { SPARKLINE_SAMPLE_STATE, SPARKLINE_SAMPLES_LIMITS, sparklineSamplesOutputViews } from '../../compute/sparkline-samples-protocol.ts'
import { estimateSparklineSamplesMemory, estimateSparklineSamplesMemoryForCounts } from '../../compute/sparkline-samples-tasks.ts'
import { readSparklineSamplesOutput } from '../../compute/sparkline-samples-results.ts'
import { FormulaIterationPending } from '../formula/formula-iteration.ts'
import { FormulaCustomPending } from '../formula/formula-custom-runtime.ts'
import type { FormulaValue } from '../formula/formula-types.ts'
import { resolveSparklineSettings } from './sparkline-model.ts'
import { sparklineCellAddress } from './sparkline-reference.ts'
import { resolveSparklineSource, sparklineResolvedAreas, sparklineSourceReadAreas,
  type SparklineSourceArea, type SparklineSourceResolution, type SparklineSourceWorkbook, type SparklineSourceExternalWorkbook } from './sparkline-source.ts'
import { createSparklineExpressionResolver, type SparklineExpressionResolver } from './sparkline-source-expression.ts'
import { SparklineSourceAccessDenied, SparklineSourceUnavailable } from './sparkline-source-errors.ts'
import { encodeSparklineScalar, sparklineSourceHidden } from './sparkline-sample-input.ts'
import { readSparklineDateAxis, sparklineDateValue } from './sparkline-date-axis.ts'
import type { SparklinePreparedBatch, SparklinePreparedSamples, SparklineSamplesPreparationOptions, SparklineWorkbookContext, SparklineExternalWorkbook } from './sparkline-compute-types.ts'

type ReadySource = Extract<SparklineSourceResolution<ExcelSheetView>, { status: 'resolved' | 'calculated' }>
interface SourcePoint { sheet?: ExcelSheetView; unitId?: string; row: number; column: number; value?: FormulaValue }
interface Plan {
  spec: SparklineSpec; source?: ReadySource; dates?: ReadySource; count: number; policy: SparklineSamplesSeries
  materializedBytes: number
  sourceStatus: NonNullable<SparklinePreparedSamples['sourceStatus']>; diagnostic?: SparklinePreparedSamples['diagnostic']
}
const cellsIn = (range: CellRange) => (range.endRow - range.startRow + 1) * (range.endCol - range.startCol + 1)
const lengthOf = (source: ReadySource) => source.status === 'calculated' ? source.rows * source.columns
  : sparklineResolvedAreas(source).reduce((sum, area) => sum + cellsIn(area.range), 0)
const materializedBytes = (source?: ReadySource) => source?.status === 'calculated' ? source.values.length * 16 : (source?.cellValues?.size ?? 0) * 48

/** All references borrow explicitly loaded contexts. Foreign scopes see the same loaded set. */
function externalContext(context: SparklineWorkbookContext): context is SparklineExternalWorkbook {
  return 'unitId' in context && typeof context.unitId === 'string'
}
function contextGraph(context: SparklineWorkbookContext): SparklineWorkbookContext[] {
  const result: SparklineWorkbookContext[] = [], seen = new Set<SparklineWorkbookContext>(), pending = [{ context, depth: 0 }]
  while (pending.length) {
    const item = pending.pop()!
    if (seen.has(item.context)) continue
    if (item.depth > 32 || seen.size >= 4096) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '迷你图已加载工作簿上下文超过预算。')
    seen.add(item.context); result.push(item.context)
    for (const book of item.context.externalWorkbooks ?? []) pending.push({ context: book, depth: item.depth + 1 })
  }
  return result
}
function sourceScopes(contexts: readonly SparklineWorkbookContext[], rootId?: string,
  configure?: (source: SparklineWorkbookContext, unitId?: string) => Partial<SparklineSourceWorkbook<ExcelSheetView>>) {
  const scopes = new Map<SparklineWorkbookContext, SparklineSourceWorkbook<ExcelSheetView>>()
  const external: SparklineSourceExternalWorkbook<ExcelSheetView>[] = []
  for (const source of contexts) {
    const unitId = 'unitId' in source ? String(source.unitId) : source.formulaWorkbook?.id ?? rootId
    const scope: SparklineSourceWorkbook<ExcelSheetView> = { sheets: source.sheets, metadata: source.metadata, externalLinks: source.formulaWorkbook?.externalLinks,
      tables: source.tables ?? source.formulaWorkbook?.tables ?? source.sheets.flatMap(sheet => sheet.tables ?? []), ...configure?.(source, unitId) }
    scopes.set(source, scope)
    if (unitId) external.push({ ...scope, unitId, aliases: externalContext(source) ? source.aliases : undefined })
  }
  // Link after construction: flat external contexts can follow a third loaded workbook without recursive copies.
  for (const scope of scopes.values()) scope.externalWorkbooks = external
  for (const scope of external) scope.externalWorkbooks = external
  return scopes
}
/** Counts coordinates without evaluating values or building another workbook model. */
export function sparklineSourceWorkload(context: SparklineWorkbookContext, sheetId: string, spec: SparklineSpec): number {
  const host = context.sheets.find(sheet => sheet.id === sheetId)
  if (!host) return 0
  const workbook = sourceScopes(contextGraph(context)).get(context)!
  let count = 0
  for (const text of [spec.sourceRange, readSparklineDateAxis(spec)?.source].filter((value): value is string => Boolean(value))) {
    const source = resolveSparklineSource(text === spec.sourceRange ? spec : text, host, workbook)
    if (source.status === 'resolved') count += lengthOf(source)
    else if (source.status === 'calculated' || source.status === 'unresolved'
      && ['expression-not-range', 'name-definition-not-range', 'name-cycle'].includes(source.reason)) return Infinity
  }
  return count
}
export function shouldPrepareSparklineSamples(context: SparklineWorkbookContext, sheetId: string, specs: readonly SparklineSpec[]): boolean {
  let count = 0
  for (const spec of specs) { count += sparklineSourceWorkload(context, sheetId, spec); if (count >= SPARKLINE_SAMPLES_LIMITS.workerThreshold) return true }
  return false
}
function requiredSpecs(sheet: ExcelSheetView, requested: readonly SparklineSpec[]): SparklineSpec[] {
  const result = new Set(requested), groups = new Set(requested.filter(spec => spec.groupId &&
    (resolveSparklineSettings(spec).extremumMin.type === 'group' || resolveSparklineSettings(spec).extremumMax.type === 'group')).map(spec => spec.groupId!))
  if (groups.size) for (const key in sheet.cells) {
    const spec = sheet.cells[key]?.sparkline
    if (spec?.groupId && groups.has(spec.groupId)) result.add(spec)
  }
  return [...result]
}
function* sourceCells(source: ReadySource): Generator<SourcePoint> {
  if (source.status === 'calculated') {
    for (let row = 0; row < source.rows; row++) for (let column = 0; column < source.columns; column++) {
      yield { row, column, value: source.values[row * source.columns + column] ?? null }
    }
  } else for (const area of sparklineResolvedAreas(source)) {
    for (let row = area.range.startRow; row <= area.range.endRow; row++) for (let column = area.range.startCol; column <= area.range.endCol; column++) {
      yield { sheet: area.sheet, unitId: area.unitId, row, column, value: source.cellValues?.get(`${row}:${column}`) }
    }
  }
}
function emptyMetrics(): ComputeMetrics {
  return { elapsedMs: 0, inputBytes: 0, estimatedPeakBytes: 0,
    boundary: { inputCopies: 0, inputBytes: 0, outputCopies: 0, outputBytes: 0, rustBufferClones: 0, controlDtoConversions: 0, jsonConversions: 0 },
    transport: { inputTransfers: 0, inputBytes: 0, outputTransfers: 0, outputBytes: 0, structuredResultMessages: 0 } }
}
function mergeMetrics(target: ComputeMetrics, source: ComputeMetrics): void {
  target.elapsedMs += source.elapsedMs; target.inputBytes += source.inputBytes
  target.estimatedPeakBytes = Math.max(target.estimatedPeakBytes, source.estimatedPeakBytes)
  for (const key of ['inputCopies', 'inputBytes', 'outputCopies', 'outputBytes', 'rustBufferClones', 'controlDtoConversions', 'jsonConversions'] as const) target.boundary[key] += source.boundary[key]
  for (const key of ['inputTransfers', 'inputBytes', 'outputTransfers', 'outputBytes', 'structuredResultMessages'] as const) target.transport[key] += source.transport[key]
  for (const key of ['preparedInputCopies', 'preparedInputBytes', 'ownershipTransfers', 'queueMs'] as const) target[key] = (target[key] ?? 0) + (source[key] ?? 0)
}

/** Discardable render data. Commands and content history retain author cells. */
export class SparklineSamplesService {
  private readonly client: OfficeComputeClient
  constructor(client: OfficeComputeClient) { this.client = client }
  async prepare(context: SparklineWorkbookContext, sheetId: string, requested: readonly SparklineSpec[], options: SparklineSamplesPreparationOptions): Promise<SparklinePreparedBatch> {
    const started = performance.now(), now = new Date(), budget = Math.min(options.memoryBudgetBytes ?? this.client.memoryBudgetBytes, this.client.memoryBudgetBytes)
    const host = context.sheets.find(sheet => sheet.id === sheetId)
    if (!host || !Number.isSafeInteger(budget) || budget <= 0) throw new ComputeError('COMPUTE_INVALID_INPUT', '迷你图工作表或计算预算无效。')
    if (options.timeoutMs !== undefined && (!Number.isFinite(options.timeoutMs) || options.timeoutMs <= 0)) throw new ComputeError('COMPUTE_INVALID_INPUT', '迷你图计算时限无效。')
    const contexts = contextGraph(context), snapshots = new Set(contexts.map(source => source.customFunctions).filter(value => value !== undefined))
    const units = new Map<string, SparklineWorkbookContext>()
    for (const source of contexts) {
      const id = 'unitId' in source ? String(source.unitId) : source.formulaWorkbook?.id ?? options.documentId
      if (units.has(id) && units.get(id)?.formulaWorkbook !== source.formulaWorkbook) throw new ComputeError('COMPUTE_INVALID_INPUT', '迷你图外部工作簿标识不唯一。')
      units.set(id, source)
    }
    let inputBytes = 0, planBytes = 0, engineBytes = 0, footprintBytes = 0, retainedOutputBytes = 0
    const assertCurrent = () => {
      if (options.signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED', '迷你图派生计算已取消。')
      if (options.timeoutMs !== undefined && performance.now() - started >= options.timeoutMs) throw new ComputeError('COMPUTE_TIMEOUT', '迷你图来源准备超过时限。')
      options.assertCurrent(); for (const snapshot of snapshots) snapshot.assertCurrent()
      if (inputBytes + planBytes + engineBytes + footprintBytes + retainedOutputBytes > budget) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '迷你图来源准备超过内存预算。')
    }
    const cooperate = async () => { assertCurrent(); await new Promise<void>(done => setTimeout(done, 0)); assertCurrent() }
    const canRead = (sheet: ExcelSheetView, range: CellRange, unitId?: string) => { assertCurrent(); return options.canReadSource?.(sheet, range, unitId) !== false }
    const reads: SparklineSourceArea<ExcelSheetView>[] = [], readKeys = new Set<string>()
    const addRead = (area: SparklineSourceArea<ExcelSheetView>) => {
      if (!canRead(area.sheet, area.range, area.unitId)) throw new SparklineSourceAccessDenied()
      const key = `${area.unitId ?? options.documentId}:${area.sheet.id}:${area.range.startRow}:${area.range.startCol}:${area.range.endRow}:${area.range.endCol}`
      if (!readKeys.has(key)) { readKeys.add(key); reads.push(area); footprintBytes += 128 + key.length * 2; assertCurrent() }
    }
    type Engine = { resolver: SparklineExpressionResolver<ExcelSheetView> }
    const engines = new Map<WorkbookModel, Engine>(), sizes = new Map<WorkbookModel, number>()
    let activeEngine: Engine | undefined
    const scopes = sourceScopes(contexts, options.documentId, (source, unitId) => ({
      customFunctions: source.customFunctions, userId: source.userId ?? context.userId, signal: options.signal, assertCurrent, memoryBudgetBytes: budget,
      canReadSource: (sheet, range, sourceUnitId) => canRead(sheet, range, sourceUnitId ?? unitId),
      expressionResolver: (expression, sheet, address) => {
        activeEngine = source.formulaWorkbook ? engines.get(source.formulaWorkbook) : undefined
        return activeEngine?.resolver(expression, sheet, address)
      },
    }))
    const ensureEngine = async (source: SparklineWorkbookContext, unitId?: string): Promise<Engine | undefined> => {
      const authority = source.formulaWorkbook
      if (!authority) return undefined
      const existing = engines.get(authority)
      if (existing) return existing
      let bytes = sizes.get(authority)
      if (bytes === undefined) {
        bytes = 4096 + authority.sheets.length * 256; let inspected = 0
        for (const sheet of authority.sheets) for (const key in sheet.cells) {
          if (sheet.cells[key]?.formula) bytes += 512
          if (bytes + inputBytes + planBytes + engineBytes + footprintBytes + retainedOutputBytes > budget) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '迷你图公式来源索引超过预算。')
          if (++inspected % 256 === 0) await cooperate()
        }
        sizes.set(authority, bytes)
      }
      engineBytes += bytes; assertCurrent()
      const ownBytes = bytes, resolver = createSparklineExpressionResolver(authority, { ...scopes.get(source)!, now, cooperate, engineBytes: ownBytes,
        onReadArea: area => addRead({ ...area, unitId: area.unitId ?? unitId }),
        retainedBytes: () => inputBytes + planBytes + engineBytes - ownBytes + footprintBytes + retainedOutputBytes })
      const engine = { resolver }; engines.set(authority, engine); return engine
    }
    const retry = async <T>(run: () => T): Promise<T> => {
      for (;;) {
        assertCurrent()
        try { return run() }
        catch (error) {
          if (error instanceof FormulaCustomPending && activeEngine) await activeEngine.resolver.resumeCustom(error)
          else if (!(error instanceof FormulaIterationPending)) throw error
          await cooperate()
        }
      }
    }
    const resolve = async (spec: SparklineSpec | string): Promise<ReadySource> => {
      let result = await retry(() => resolveSparklineSource(spec, host, scopes.get(context)!))
      if (result.status === 'unresolved' && ['expression-not-range', 'name-definition-not-range'].includes(result.reason)) {
        for (const source of contexts) await ensureEngine(source, 'unitId' in source ? String(source.unitId) : options.documentId)
        result = await retry(() => resolveSparklineSource(spec, host, scopes.get(context)!))
      }
      if (result.status !== 'resolved' && result.status !== 'calculated') throw new SparklineSourceUnavailable(result.status, result.reason)
      for (const area of sparklineSourceReadAreas(result)) addRead(area)
      return result
    }
    const redact = (error: unknown): Pick<Plan, 'sourceStatus' | 'diagnostic'> => {
      if (options.strictSources) throw error
      if (error instanceof SparklineSourceAccessDenied) return { sourceStatus: 'denied', diagnostic: { reason: 'source-permission-denied', message: error.message } }
      if (error instanceof SparklineSourceUnavailable) return { sourceStatus: error.sourceStatus, diagnostic: { reason: error.reason, message: error.message } }
      if (error instanceof TypeError) return { sourceStatus: 'invalid', diagnostic: { reason: 'source-syntax-invalid', message: error.message } }
      throw error
    }
    const resetEngines = () => { engines.clear(); activeEngine = undefined; engineBytes = 0 }
    const makePlan = async (spec: SparklineSpec): Promise<Plan> => {
      const settings = resolveSparklineSettings(spec), maxPoints = typeof options.maxPoints === 'function' ? options.maxPoints(spec) : options.maxPoints ?? 2048
      if (!Number.isSafeInteger(maxPoints) || maxPoints < 4 || maxPoints > SPARKLINE_SAMPLES_LIMITS.maxPoints) throw new ComputeError('COMPUTE_INVALID_INPUT', '迷你图点预算必须为 4..8192 的整数。')
      const policy = { sourceCount: 0, type: settings.type, emptyCells: settings.emptyCells, nonNumericCells: settings.nonNumericCells,
        containHiddenCells: settings.containHiddenCells, dateAxis: false, maxPoints }
      try {
        const source = await resolve(spec), dateAxis = readSparklineDateAxis(spec), dates = dateAxis ? await resolve(dateAxis.source) : undefined, count = lengthOf(source)
        if (dateAxis && (!dates || lengthOf(dates) !== count)) throw new SparklineSourceUnavailable('invalid', 'date-axis-source-length-mismatch')
        return { spec, source, dates, count, policy: { ...policy, sourceCount: count, dateAxis: Boolean(dateAxis) }, sourceStatus: 'ready',
          materializedBytes: materializedBytes(source) + materializedBytes(dates) }
      } catch (error) { const status = redact(error); resetEngines(); return { spec, count: 0, policy, materializedBytes: 0, ...status } }
    }
    const readPoint = async (point: SourcePoint) => {
      const source = point.unitId === undefined ? context : units.get(point.unitId)
      if (!source) throw new SparklineSourceUnavailable('unresolved', 'external-workbook-not-loaded')
      const cell = point.sheet?.cells[sparklineCellAddress(point.row, point.column)]
      let value = point.value
      if (point.sheet && value === undefined) {
        const engine = await ensureEngine(source, point.unitId ?? options.documentId)
        if (engine) value = await retry(() => { activeEngine = engine; return engine.resolver.readCell(point.sheet!, point.row, point.column) })
        else if (cell?.formula || cell?.metadata?.formulaSpillOwner !== undefined) throw new SparklineSourceUnavailable('unresolved', 'formula-authority-unavailable')
      }
      return { cell, value, date1904: source.formulaWorkbook?.date1904 ?? source.metadata?.date1904 === true }
    }
    const specs = requiredSpecs(host, requested), samples = new Map<SparklineSpec, SparklinePreparedSamples>(), groups = new Map<string, { min: number; max: number }>(), metrics = emptyMetrics()
    let plans: Plan[] = [], completed = 0, batchInputCount = 0, batchOutputCount = 0
    const flush = async () => {
      if (!plans.length) return
      const params: SparklineSamplesParams = { series: plans.map(plan => plan.policy) }, memory = estimateSparklineSamplesMemory(params)
      let surrounding = planBytes + engineBytes + footprintBytes + retainedOutputBytes
      if (memory.estimatedPeakBytes + surrounding > budget) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '迷你图当前批次与保留结果超过峰值预算。')
      const length = plans.reduce((sum, plan) => sum + plan.count, 0)
      inputBytes = memory.inputBytes; assertCurrent()
      const task: SparklineSamplesTask = { kind: 'sparklineSamples', values: new Float64Array(length), states: new Uint8Array(length),
        dates: new Float64Array(length), offsets: new Uint32Array(plans.length + 1), params }
      let offset = 0, inspected = 0
      for (let index = 0; index < plans.length; index++) {
        const plan = plans[index]!; task.offsets[index] = offset
        try {
          if (plan.source) {
            let local = 0
            for (const point of sourceCells(plan.source)) {
              const scalar = await readPoint(point), input = encodeSparklineScalar(scalar.cell, scalar.value, scalar.date1904), at = offset + local++
              task.values[at] = input.value; task.states[at] = input.state | (point.sheet && sparklineSourceHidden(point.sheet, point.row, point.column) ? SPARKLINE_SAMPLE_STATE.hidden : 0)
              if (++inspected % 256 === 0) await cooperate()
            }
          }
          if (plan.dates) {
            let local = 0
            for (const point of sourceCells(plan.dates)) {
              const scalar = await readPoint(point), value = sparklineDateValue(scalar.cell, scalar.date1904, scalar.value), at = offset + local++
              if (value !== null) { task.dates[at] = value; task.states[at] = task.states[at]! | SPARKLINE_SAMPLE_STATE.date }
              if (++inspected % 256 === 0) await cooperate()
            }
          }
        } catch (error) {
          Object.assign(plan, redact(error)); resetEngines()
          task.values.fill(0, offset, offset + plan.count); task.states.fill(0, offset, offset + plan.count); task.dates.fill(0, offset, offset + plan.count)
        }
        offset += plan.count
      }
      task.offsets[plans.length] = offset
      assertCurrent()
      // A shared conservative footprint avoids copying cumulative dependencies into every spec.
      // A revoked dependency discards this whole disposable candidate before publication.
      for (const area of reads) if (!canRead(area.sheet, area.range, area.unitId)) throw new SparklineSourceAccessDenied()
      // Cell reads may create formula sessions and add real dependencies after the initial estimate.
      surrounding = planBytes + engineBytes + footprintBytes + retainedOutputBytes
      if (memory.estimatedPeakBytes + surrounding > budget) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '迷你图实际来源准备与当前批次超过峰值预算。')
      this.client.setDocumentRevision(options.documentId, options.modelRevision)
      const result = await this.client.submit(task, { documentId: options.documentId, modelRevision: options.modelRevision, ownership: 'transfer', signal: options.signal,
        priority: 'background', timeoutMs: options.timeoutMs === undefined ? undefined : Math.max(1, options.timeoutMs - (performance.now() - started)), memoryBudgetBytes: budget,
        onProgress: progress => options.onProgress?.({ ...progress, phase: completed + plans.length === specs.length ? progress.phase : 'computing',
          ratio: (completed + progress.ratio * plans.length) / specs.length, processed: completed + Math.floor(progress.ratio * plans.length), total: specs.length, unit: 'jobs' }) }).promise
      inputBytes = 0; assertCurrent()
      for (const area of reads) if (!canRead(area.sheet, area.range, area.unitId)) throw new SparklineSourceAccessDenied()
      const output = readSparklineSamplesOutput(result.output, params)
      if (!output || result.documentId !== options.documentId || result.modelRevision !== options.modelRevision) throw new ComputeError('COMPUTE_STALE_RESULT', '迷你图样本的版本或协议已失效。')
      retainedOutputBytes += sparklineSamplesOutputViews(output).reduce((sum, view) => sum + view.byteLength, 0) + output.values.length * 16 + plans.length * 256
      assertCurrent()
      mergeMetrics(metrics, result.metrics)
      metrics.estimatedPeakBytes = Math.max(metrics.estimatedPeakBytes, memory.estimatedPeakBytes + surrounding)
      for (let index = 0; index < plans.length; index++) {
        const plan = plans[index]!, start = output.offsets[index]!, end = output.offsets[index + 1]!, summary = output.summaries[index]!, flags = output.flags.subarray(start, end)
        const ready = plan.sourceStatus === 'ready', extent = ready && summary.min !== null && summary.max !== null ? { min: summary.min, max: summary.max } : undefined
        samples.set(plan.spec, { sourceStatus: plan.sourceStatus, diagnostic: plan.diagnostic,
          samples: ready ? Array.from(output.values.subarray(start, end), (value, point) => flags[point]! & 3 ? flags[point]! & 1 ? 'gap' : 'connect' : value) : [],
          x: ready ? output.x.subarray(start, end) : new Float64Array(), indices: ready ? output.indices.subarray(start, end) : new Uint32Array(),
          flags: ready ? flags : new Uint8Array(), extrema: extent, sampleCount: ready ? summary.sampleCount : 0, numericCount: ready ? summary.numericCount : 0,
          pieTotal: ready ? summary.pieTotal : null, dateAxis: ready && summary.dateAxis, sources: ready ? reads : [] })
        if (plan.spec.groupId && extent) {
          const key = `${sheetId}:${plan.spec.groupId}`, previous = groups.get(key)
          groups.set(key, previous ? { min: Math.min(previous.min, extent.min), max: Math.max(previous.max, extent.max) } : extent)
        }
      }
      completed += plans.length; plans = []; planBytes = 0; batchInputCount = 0; batchOutputCount = 0
      resetEngines(); assertCurrent()
    }
    assertCurrent()
    for (const spec of specs) {
      if (plans.length === SPARKLINE_SAMPLES_LIMITS.maxSeries) await flush()
      const plan = await makePlan(spec), outputCount = Math.min(plan.count, plan.policy.maxPoints)
      const exceedsBudget = () => {
        const inputCount = batchInputCount + plan.count
        const memory = estimateSparklineSamplesMemoryForCounts(inputCount, batchOutputCount + outputCount, plans.length + 1)
        return inputCount > SPARKLINE_SAMPLES_LIMITS.maxSamples
          || memory.estimatedPeakBytes + planBytes + plan.materializedBytes + engineBytes + footprintBytes + retainedOutputBytes > budget
      }
      if (plans.length && exceedsBudget()) await flush()
      if (exceedsBudget()) throw new ComputeError('COMPUTE_MEMORY_LIMIT', '迷你图单个来源或保留结果超过预算。')
      batchInputCount += plan.count; batchOutputCount += outputCount
      planBytes += plan.materializedBytes; plans.push(plan); assertCurrent()
      if (plans.length % 64 === 0) await cooperate()
    }
    await flush(); assertCurrent()
    metrics.totalMs = performance.now() - started
    return { samples, groups, metrics }
  }
}
