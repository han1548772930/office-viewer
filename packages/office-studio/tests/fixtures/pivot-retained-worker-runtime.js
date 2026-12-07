import { OfficeComputeClient } from '../../src/compute/client.ts'
import { estimateTaskMemory, taskViews } from '../../src/compute/tasks.ts'
import { createCell } from '../../src/domain/model.ts'
import { calculatePivotReport, pivotOutputValues } from '../../src/features/pivot/services/pivot-engine.ts'
import { createPivotChartReport, applyPivotChartEdit } from '../../src/features/pivot/services/pivot-chart-engine.ts'
import { withDeferredPivotRendering } from '../../src/features/pivot/services/pivot-calculation-runtime.ts'
import { pendingPivotReports, prepareCandidatePivotReports } from '../../src/features/pivot/services/pivot-computation.ts'
import { sheetCellRecordValue } from '../../src/features/sheet-workbench/sheet-record-value.ts'
import { PIVOT_SHOW_DATA_AS_RECORDS, pivotShowDataAsFields, pivotShowDataAsWorkbook } from './pivot-show-data-as-fixture.js'

const clone = value => structuredClone(value)
const detached = view => { try { new Uint8Array(view.buffer, 0, 0); return false } catch { return true } }
function pair(rows = 512, aggregation = 'sum') {
  const before = pivotShowDataAsWorkbook({ ownership: 'linked' }), candidate = clone(before)
  const data = candidate.sheets.find(sheet => sheet.id === 'show-data'), ordinary = candidate.pivotTables[0]
  data.rowCount = Math.max(data.rowCount, rows + 10)
  for (let index = 0; index < rows; index++) for (let column = 0; column < 5; column++) {
    const row = index + 2, col = column + 2
    data.cells[`${row}:${col}`] = createCell(row, col, PIVOT_SHOW_DATA_AS_RECORDS[index % PIVOT_SHOW_DATA_AS_RECORDS.length][column])
  }
  withDeferredPivotRendering(candidate, () => {
    ordinary.source.range.endRow = rows + 1; ordinary.revision++
    ordinary.fields.find(field => field.area === 'value').aggregation = aggregation
    candidate.pivotCaches[0].source.range.endRow = rows + 1; candidate.pivotCaches[0].revision++
    const input = { ...clone(ordinary.source), pivotCacheId: ordinary.pivotCacheId,
      range: { startRow: 1, endRow: rows + 1, startColumn: 2, endColumn: 6 } }
    const owned = createPivotChartReport(candidate, input, 'show-host', 'native-owned-report')
    const chart = clone(candidate.charts[0]); chart.id = 'native-owned-chart'; delete chart.pivotTableId
    chart.ownedPivot = owned; chart.source = { sheetId: data.id, range: clone(ordinary.source.range), orientation: 'columns' }
    candidate.charts.push(chart)
    const fields = pivotShowDataAsFields(); fields.find(field => field.area === 'value').aggregation = aggregation
    applyPivotChartEdit(candidate, chart, { type: 'setFieldsConfig', config: { fields, options: clone(ordinary.options) } })
  })
  return { before, candidate, ordinary, owned: candidate.charts.find(chart => chart.id === 'native-owned-chart').ownedPivot }
}

/** Observe genuine production Worker traffic. No result or compute stage is
 * replaced; the sole submit wrapper records ownership before/after forwarding. */
export function createPivotRetainedWorkerRuntime() {
  const events = [], submissions = [], listeners = new Set(), workers = []
  const client = new OfficeComputeClient({ workerFactory() {
    const worker = new Worker(new URL('../../src/compute/compute.worker.ts', import.meta.url), { type: 'module', name: 'pivot-retained-real-worker' })
    workers.push(worker)
    const terminate = worker.terminate.bind(worker)
    worker.terminate = () => {
      terminate()
      for (const listener of [...listeners]) listener({ type: 'fixture-transport-released', worker })
    }
    worker.addEventListener('message', event => {
      events.push(event.data)
      for (const listener of [...listeners]) listener(event.data)
    })
    return worker
  } })
  const compute = { get memoryBudgetBytes() { return client.memoryBudgetBytes }, submit(task, context) {
    const views = taskViews(task), memory = estimateTaskMemory(task)
    const record = { sourceCells: task.params.sourceCells, snapshotValues: task.snapshot.values.length,
      inputBytes: memory.inputBytes, kind: task.kind, revision: context.modelRevision, callerDetached: false }
    submissions.push(record)
    const job = client.submit(task, context); record.callerDetached = views.every(detached)
    return job
  } }
  async function prepare(candidate, before, options = {}) {
    const version = options.modelRevision ?? 0
    return prepareCandidatePivotReports(candidate, before, compute, { documentId: candidate.id, modelRevision: version,
      userId: 'local-user', assertCurrent() {
        if (!client.isCurrent({ documentId: candidate.id, modelRevision: version })) {
          throw Object.assign(new Error('native candidate version changed'), { code: 'COMPUTE_STALE_RESULT' })
        }
      }, ...options })
  }
  function packet(unitId) { return events.findLast(event => event.type === 'result' && event.context.unitId === unitId && event.output.kind === 'pivotReport') }
  return {
    async calculate(change = 'none', aggregation = 'sum') {
      let { before, candidate, ordinary, owned } = pair(512, aggregation)
      try {
        client.setDocumentRevision(candidate.id, 0)
        await prepare(candidate, before)
        let typedBefore, typedAfter, rawBefore, rawAfter
        if (change !== 'none') {
          before = clone(candidate); candidate = clone(candidate)
          ordinary = candidate.pivotTables[0]; owned = candidate.charts.find(chart => chart.id === 'native-owned-chart').ownedPivot
          const cell = candidate.sheets.find(sheet => sheet.id === 'show-data').cells[change === 'raw' ? '2:6' : '2:4']
          typedBefore = sheetCellRecordValue(cell, candidate.date1904); rawBefore = cell.value
          if (change === 'raw') cell.value++
          else if (change === 'format') cell.style.numberFormat = 'yyyy-mm-dd'
          else if (change === 'date') cell.dataType = 'date'
          else if (change === 'cachedDate') { cell.formula = '=2024'; cell.cachedDataType = 'date' }
          else if (change === 'error') cell.metadata = { ...cell.metadata, error: '#DIV/0!' }
          else throw new Error('Unknown native dirty sample')
          typedAfter = sheetCellRecordValue(cell, candidate.date1904); rawAfter = cell.value
        }
        const requested = change === 'none' ? [] : pendingPivotReports(before, candidate).map(request => request.id)
        const sourceBefore = JSON.stringify(candidate.sheets.find(sheet => sheet.id === 'show-data').cells)
        // Recompute the oracle from changed source cells, bypassing the retained owned report.
        const expectedOrdinary = calculatePivotReport(candidate, ordinary, {}), expectedOwned = calculatePivotReport(candidate, owned, {})
        if (change !== 'none') await prepare(candidate, before)
        const actualPacket = packet(candidate.id)
        if (!actualPacket) throw new Error('Production pivot Worker returned no result')
        return { requested, typedBefore, typedAfter, rawBefore, rawAfter,
          sourceUnchanged: sourceBefore === JSON.stringify(candidate.sheets.find(sheet => sheet.id === 'show-data').cells),
          values: pivotOutputValues(candidate, ordinary), expectedValues: expectedOrdinary.values,
          rowAxis: ordinary.axisOutput.rowAxis, expectedRowAxis: expectedOrdinary.rowAxis,
          columnAxis: ordinary.axisOutput.columnAxis, expectedColumnAxis: expectedOrdinary.columnAxis,
          drillDownMap: ordinary.drillDownMap, expectedDrillDownMap: expectedOrdinary.drillDownMap,
          owned: owned.calculatedReport, expectedOwned, ownedWrites: owned.generatedCellKeys ?? [],
          engineVersion: actualPacket.engineVersion, context: actualPacket.context, metrics: actualPacket.metrics,
          kernels: actualPacket.output.kernelCount, queries: actualPacket.output.queryCount, visitedRows: actualPacket.output.visitedRows,
          reportCount: actualPacket.output.reportCount, submissions: clone(submissions), workerCount: workers.length }
      } finally { client.forgetDocument(candidate.id) }
    },
    async lifecycle(action) {
      const { before, candidate } = pair(8192), authored = clone(candidate), controller = new AbortController()
      client.setDocumentRevision(candidate.id, 0)
      let triggered = false
      let cancellationWorker
      // A rejected job can still own memory until the Worker acknowledges cancellation
      // or the grace timer retires it. Observe that boundary before recovery submission.
      const release = new Promise((resolve, reject) => {
        const timer = setTimeout(() => { listeners.delete(observeRelease); reject(new Error('Canceled Worker did not release its task')) }, 10_000)
        function observeRelease(event) {
          if (!triggered) return
          if (event.type === 'fixture-transport-released' && event.worker === cancellationWorker
            || ['cancelled', 'result', 'error'].includes(event.type) && event.context?.unitId === candidate.id) {
            clearTimeout(timer); listeners.delete(observeRelease); resolve()
          }
        }
        listeners.add(observeRelease)
      })
      release.catch(() => {})
      const observe = event => {
        if (triggered || event.type !== 'progress' || event.context.unitId !== candidate.id || event.context.kind !== 'pivotReport' || event.ratio !== 0) return
        triggered = true; cancellationWorker = workers.at(-1)
        if (action === 'cancel') controller.abort()
        else if (action === 'revision') client.setDocumentRevision(candidate.id, 1)
        else if (action === 'close') client.forgetDocument(candidate.id)
        else throw new Error('Unknown native lifecycle sample')
      }
      listeners.add(observe)
      try {
        const rejected = await prepare(candidate, before, { signal: controller.signal }).then(() => ({ code: 'unexpected-success' }),
          error => ({ code: error.code, message: error.message }))
        const unchanged = JSON.stringify(candidate) === JSON.stringify(authored)
        listeners.delete(observe); client.forgetDocument(candidate.id)
        await release
        const recovery = pair(256); client.setDocumentRevision(recovery.candidate.id, 0)
        await prepare(recovery.candidate, recovery.before)
        return { triggered, rejected, unchanged, recoveryEngineVersion: packet(recovery.candidate.id)?.engineVersion,
          recoveryKernels: packet(recovery.candidate.id)?.output.kernelCount }
      } finally { listeners.delete(observe); client.forgetDocument(candidate.id) }
    },
    dispose() { listeners.clear(); client.dispose() },
  }
}
