import type { CellScalar, PivotFieldModel, PivotTableModel } from '../domain/model.ts'
import { ComputeError } from './errors.ts'
import { decodeFormulaWorkbook } from './formula-workbook-codec.ts'
import { encodeFormulaValues } from './formula-value-buffer.ts'
import { pivotOutputViews, type PivotReportTask, type PivotReportOutput } from './pivot-protocol.ts'
import type { LoadedComputeWasm, WasmPivotAggregateTable } from './wasm.worker.ts'
import { readBoundaryCopyStats, requireIndependentOutput, requireMatchingWasmResult } from '../platform/wasm/task-protocol.ts'
import type { BoundaryCopyStats, WasmTaskControl } from '../platform/wasm/task-protocol.ts'
import { calculatePivotReportAsync, filterPivotValueRecordsAsync, pivotGroupedLabel, selectPivotSourceRecordsAsync,
  type PivotCalculationResult, type PivotCalculationRuntime } from '../features/pivot/services/pivot-engine.ts'
import { PIVOT_AGGREGATION_CODES } from '../features/pivot/services/pivot-aggregate.ts'

export interface PivotWireReport extends Omit<PivotCalculationResult, 'values'> { id: string; chartId?: string; revision: number; rows: number; columns: number; start: number }
interface Query { key: string; column: number; operation: number; dimensions: Array<{ dimension: number; items: number[] }> }
const scalarKey = (value: CellScalar): string => typeof value === 'number' && Object.is(value,-0) ? 'number:-0' : JSON.stringify([typeof value,value])

export async function calculatePivotReports(loaded: LoadedComputeWasm, task: PivotReportTask, context: WasmTaskControl,
  check: () => void, progress: (ratio: number) => void) {
  const yieldWork = async () => { check(); await loaded.module.compute_yield(); check() }
  const scheduler = { check, yieldWork }
  const boundary: BoundaryCopyStats = { inputCopies:0,inputBytes:0,outputCopies:0,outputBytes:0,rustBufferClones:0,controlDtoConversions:0,jsonConversions:0 }
  const addBoundary = (value: BoundaryCopyStats) => { for (const key of Object.keys(boundary) as Array<keyof BoundaryCopyStats>) boundary[key] += value[key] }
  const workbook = await decodeFormulaWorkbook(task.snapshot,context.budget.maxInputBytes,check,yieldWork)
  if (workbook.id !== context.unitId) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH','透视快照与任务内容单元不一致')
  const flat: CellScalar[] = [], details: PivotWireReport[] = []
  let kernelCount = 0, queryCount = 0, visitedRows = 0
  for (let reportIndex = 0; reportIndex < task.params.reports.length; reportIndex++) {
    check()
    const request = task.params.reports[reportIndex]!
    const chart = request.chartId === undefined ? undefined : workbook.charts?.find(chart => chart.id === request.chartId)
    const report: PivotTableModel | undefined = request.chartId === undefined
      ? workbook.pivotTables?.find(report => report.id === request.id) : chart?.ownedPivot
    if (!report || report.id !== request.id || report.revision !== request.revision
      || report.source.range.endRow-report.source.range.startRow !== request.sourceRows
      || report.source.range.endCol-report.source.range.startCol+1 !== request.sourceColumns) {
      throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH','透视报告身份、版本或来源范围不匹配')
    }
    const fields = report.fields.filter(field => field.area !== 'value'), values = report.fields.filter(field => field.area === 'value')
    if (fields.length !== request.dimensionCount || values.length !== request.valueColumns) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH','透视报告字段维度不匹配')
    const records = await selectPivotSourceRecordsAsync(workbook,report,scheduler), rowCount = records.length
    const valueColumns = new Map(values.map((field,index) => [field.id,index]))
    const dimensionIndexes = new Map(fields.map((field,index) => [field.id,index]))
    const labels = new Uint32Array(rowCount*fields.length), numeric = new Float64Array(rowCount*values.length), states = new Uint8Array(numeric.length)
    const dictionaries: Map<string,number>[] = fields.map(() => new Map())
    for (let row = 0; row < rowCount; row++) {
      const record = records[row]!
      fields.forEach((field,dimension) => {
        const label = pivotGroupedLabel(field,record.values[field.sourceColumn-report.source.range.startCol] ?? null,workbook.date1904)
        const key = scalarKey(label), dictionary = dictionaries[dimension]!
        let id = dictionary.get(key)
        if (id === undefined) { id = dictionary.size+1; dictionary.set(key,id) }
        labels[dimension*rowCount+row] = id
      })
      values.forEach((field,column) => {
        const value = record.values[field.sourceColumn-report.source.range.startCol] ?? null, offset = column*rowCount+row
        if (typeof value === 'number' && Number.isFinite(value)) { numeric[offset]=value; states[offset]=1 }
        else if (value !== null && value !== '') states[offset]=2
      })
      if (row % 4096 === 0) await yieldWork()
    }
    let table: WasmPivotAggregateTable | undefined
    try {
      if (values.length) {
        table = loaded.module.create_pivot_aggregate_table(numeric,states,labels,{context,params:{rowCount,valueColumns:values.length,dimensionCount:fields.length}})
        if (!table || ['aggregate_batch','set_selection','metadata','free'].some(key => typeof Reflect.get(table!,key) !== 'function')) {
          throw new ComputeError('COMPUTE_WASM_API_MISSING','透视内核缺少保留列与批量查询接口')
        }
        kernelCount++
      }
      let planning = true
      const pending = new Map<string,Query>(), results = new Map<string,CellScalar>()
      const aggregate: NonNullable<PivotCalculationRuntime['aggregateScope']> = (field: PivotFieldModel,filters,peers) => {
        const column = valueColumns.get(field.id), operation = PIVOT_AGGREGATION_CODES[field.aggregation ?? 'sum']
        if (column === undefined || operation === undefined) throw new ComputeError('COMPUTE_INVALID_INPUT','透视聚合字段不可用')
        const dimensions: Query['dimensions'] = []
        for (const [id,label] of Object.entries(filters)) {
          if (id === peers?.fieldId) continue
          const dimension = dimensionIndexes.get(id)
          if (dimension === undefined) throw new ComputeError('COMPUTE_INVALID_INPUT','透视聚合标签字段不可用')
          dimensions.push({dimension,items:[dictionaries[dimension]!.get(scalarKey(label)) ?? 0]})
        }
        if (peers) {
          const dimension = dimensionIndexes.get(peers.fieldId)
          if (dimension === undefined) throw new ComputeError('COMPUTE_INVALID_INPUT','透视聚合基准字段不可用')
          dimensions.push({dimension,items:[...new Set(peers.items.map(item => dictionaries[dimension]!.get(scalarKey(item)) ?? 0))].sort((a,b)=>a-b)})
        }
        dimensions.sort((a,b)=>a.dimension-b.dimension)
        const key = JSON.stringify([column,operation,dimensions])
        if (planning) {
          if (!pending.has(key)) {
            const bytes = 192+dimensions.reduce((sum,entry)=>sum+32+entry.items.length*8,0)
            queryBytes += bytes
            if (queryBytes > context.budget.maxWorkingBytes/4) throw new ComputeError('COMPUTE_MEMORY_LIMIT','透视查询计划超过内存预算')
            pending.set(key,{key,column,operation,dimensions})
          }
          // A finite nonzero placeholder enumerates a superset of every
          // numeric Show Values As dependency. It is never applied to a model.
          return 1
        }
        if (!results.has(key)) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH','透视结果缺少已规划的聚合查询')
        return results.get(key)!
      }
      let queryBytes = 0
      const run = async () => {
        if (!pending.size) return
        if (!table) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH','透视查询没有数值列所有者')
        const jobs = [...pending.values()]
        for (let start = 0; start < jobs.length; start += 512) {
          check()
          const batch = jobs.slice(start,start+512), columns = Uint32Array.from(batch.map(job=>job.column)), operations = Uint8Array.from(batch.map(job=>job.operation))
          const offsets = [0], dimensions: number[] = [], itemOffsets = [0], items: number[] = []
          for (const job of batch) {
            for (const constraint of job.dimensions) { dimensions.push(constraint.dimension); for (const item of constraint.items) items.push(item); itemOffsets.push(items.length) }
            offsets.push(dimensions.length)
          }
          const result = table.aggregate_batch(columns,operations,Uint32Array.from(offsets),Uint32Array.from(dimensions),Uint32Array.from(itemOffsets),Uint32Array.from(items))
          try {
            if (!result || ['copy_values','copy_states','metadata','free'].some(key=>typeof Reflect.get(result,key)!=='function')) throw new ComputeError('COMPUTE_WASM_API_MISSING','透视批次缺少结果所有权接口')
            const numbers = result.copy_values(), resultStates = result.copy_states()
            requireIndependentOutput(numbers,loaded.memory); requireIndependentOutput(resultStates,loaded.memory)
            const metadata = requireMatchingWasmResult(result.metadata(),context)
            if (!(numbers instanceof Float64Array) || !(resultStates instanceof Uint8Array) || numbers.length !== batch.length || resultStates.length !== batch.length
              || metadata.length !== batch.length || !Number.isSafeInteger(metadata.visitedRows) || Number(metadata.visitedRows)<0) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH','透视批次结果数量或工作量无效')
            for (let index = 0; index < batch.length; index++) {
              const state = resultStates[index]!, value = numbers[index]!
              if (state>2 || !Number.isFinite(value) || state!==1 && value!==0) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH','透视批次数值状态无效')
              results.set(batch[index]!.key,state===0?null:state===2?'#NUM!':value)
            }
            queryCount += batch.length; visitedRows += Number(metadata.visitedRows); addBoundary(readBoundaryCopyStats(metadata.transfer))
          } finally { result.free() }
          await yieldWork()
        }
      }
      // Value filters aggregate against the same label-selected input for every
      // active dimension, then publish a single selected-row mask.
      await filterPivotValueRecordsAsync(records,report,workbook,aggregate,scheduler)
      await run(); planning=false
      const selected = await filterPivotValueRecordsAsync(records,report,workbook,aggregate,scheduler)
      if (table) {
        const selectedRows = new Set<number>(), selection = new Uint8Array(records.length)
        for (let row = 0; row < selected.length; row++) { selectedRows.add(selected[row]!.row); if (row%1024===0) await yieldWork() }
        for (let row = 0; row < records.length; row++) { selection[row]=Number(selectedRows.has(records[row]!.row)); if (row%1024===0) await yieldWork() }
        table.set_selection(selection)
      }
      pending.clear(); results.clear(); queryBytes=0; planning=true
      const maxOutputCells = task.params.maxOutputCells-flat.length
      if (maxOutputCells<1) throw new ComputeError('COMPUTE_MEMORY_LIMIT','透视报告总输出超过预算')
      await calculatePivotReportAsync(workbook,report,{records:selected,aggregateScope:aggregate,maxOutputCells},scheduler)
      await run(); planning=false
      const result = await calculatePivotReportAsync(workbook,report,{records:selected,aggregateScope:aggregate,maxOutputCells},scheduler)
      const { values: matrix,...metadata } = result, start=flat.length
      for (const row of matrix) for (const value of row) { flat.push(value); if (flat.length%1024===0) await yieldWork() }
      details.push({...metadata,id:report.id,...(request.chartId===undefined?{}:{chartId:request.chartId}),revision:report.revision,
        rows:matrix.length,columns:matrix[0]?.length ?? 0,start})
      if (table) addBoundary(readBoundaryCopyStats(requireMatchingWasmResult(table.metadata(),context).transfer))
    } finally { table?.free() }
    progress((reportIndex+1)/Math.max(1,task.params.reports.length)); await yieldWork()
  }
  const data = await encodeFormulaValues(flat,context.budget.maxOutputBytes,check,yieldWork)
  const detailsBytes = new TextEncoder().encode(JSON.stringify({version:1,reports:details}))
  const output: PivotReportOutput = {kind:'pivotReport',data,detailsBytes,kernelCount,queryCount,visitedRows,reportCount:details.length}
  const views = pivotOutputViews(output)
  if (views.reduce((sum,view)=>sum+view.byteLength,0)>context.budget.maxOutputBytes) throw new ComputeError('COMPUTE_MEMORY_LIMIT','透视结果编码超过输出预算')
  check(); progress(1)
  return {output,boundary,buffers:views.map(view=>requireIndependentOutput(view,loaded.memory))}
}
