import type { CellScalar, PivotAxisOutputEntry, PivotTableModel, WorkbookModel } from '../../../domain/model.ts'
import { equivalentModelData } from '../../../platform/commands/model-equivalence.ts'
import type { OfficeComputeClient } from '../../../compute/client.ts'
import { ComputeError } from '../../../compute/errors.ts'
import { isRecord, type ComputeMetrics, type ComputeProgress } from '../../../compute/protocol.ts'
import { encodeFormulaWorkbook, yieldFormulaHost } from '../../../compute/formula-workbook-codec.ts'
import { formulaWorkbookByteLength } from '../../../compute/formula-workbook-protocol.ts'
import { decodeFormulaValues } from '../../../compute/formula-value-buffer.ts'
import { estimatePivotMemory } from '../../../compute/pivot-tasks.ts'
import type { PivotReportRequest, PivotReportTask, PivotWireReport } from '../../../compute/pivot-protocol.ts'
import { applyPivotCalculation, calculatePivotReport, type PivotCalculationResult } from './pivot-engine.ts'
import { assertPivotReportEditPermission, assertPivotReportReadPermission } from './pivot-report-permissions.ts'
import { synchronizeLinkedPivotChartReports } from './pivot-chart-report-lifecycle.ts'
import { sheetCellRecordValue } from '../../sheet-workbench/sheet-record-value.ts'

function reports(workbook: WorkbookModel): Array<{ report: PivotTableModel; chartId?: string }> {
  return [...(workbook.pivotTables ?? []).map(report=>({report})),
    ...(workbook.charts ?? []).flatMap(chart=>chart.ownedPivot?[{report:chart.ownedPivot,chartId:chart.id}]:[])]
}
function sourceChanged(before: WorkbookModel, after: WorkbookModel, report: PivotTableModel): boolean {
  const previous = before.sheets.find(sheet=>sheet.id===report.source.subUnitId), current = after.sheets.find(sheet=>sheet.id===report.source.subUnitId)
  if (!previous || !current) return previous !== current
  const range = report.source.range
  const inside = (key: string) => { const [row,col]=key.split(':').map(Number); return row!>=range.startRow&&row!<=range.endRow&&col!>=range.startCol&&col!<=range.endCol }
  for (const key of new Set([...Object.keys(previous.cells),...Object.keys(current.cells)])) {
    if (!inside(key)) continue
    const beforeCell = previous.cells[key], afterCell = current.cells[key]
    // Aggregations read raw stored values; member/date/error filters read their
    // canonical typed values. Both inputs must invalidate the same report cache.
    if (!equivalentModelData(beforeCell?.value,afterCell?.value)
      || !equivalentModelData(sheetCellRecordValue(beforeCell,before.date1904),sheetCellRecordValue(afterCell,after.date1904))) return true
  }
  return before.date1904 !== after.date1904
}
export function pendingPivotReports(before: WorkbookModel, candidate: WorkbookModel): PivotReportRequest[] {
  const previous = new Map(reports(before).map(owner=>[owner.chartId===undefined?`table:${owner.report.id}`:`chart:${owner.chartId}`,owner.report]))
  return reports(candidate).flatMap(owner=>{
    const report=owner.report, old=previous.get(owner.chartId===undefined?`table:${report.id}`:`chart:${owner.chartId}`)
    if (report.source.unitId !== candidate.id || !candidate.sheets.some(sheet=>sheet.id===report.source.subUnitId)) return []
    const missingOwnedOutput = owner.chartId !== undefined && report.calculatedReport?.revision !== report.revision
    if (old && !missingOwnedOutput && equivalentModelData(old,report, ['outputRange', 'generatedCellKeys', 'drillDownMap', 'axisOutput', 'calculatedReport'])
      && !sourceChanged(before,candidate,report)) return []
    return [{id:report.id,...(owner.chartId===undefined?{}:{chartId:owner.chartId}),revision:report.revision,
      sourceRows:report.source.range.endRow-report.source.range.startRow,sourceColumns:report.source.range.endCol-report.source.range.startCol+1,
      dimensionCount:report.fields.filter(field=>field.area!=='value').length,valueColumns:report.fields.filter(field=>field.area==='value').length}]
  })
}
const scalar = (value: unknown): value is CellScalar => value===null||typeof value==='string'||typeof value==='boolean'||typeof value==='number'&&Number.isFinite(value)
export function invalidateStaleOwnedPivotReports(before: WorkbookModel, candidate: WorkbookModel): void {
  const previous = new Map((before.charts ?? []).map(chart=>[chart.id,chart.ownedPivot]))
  for (const chart of candidate.charts ?? []) if (chart.ownedPivot?.calculatedReport) {
    const old = previous.get(chart.id), report = chart.ownedPivot
    if (!old || !equivalentModelData(old,report,['outputRange','generatedCellKeys','drillDownMap','axisOutput','calculatedReport'])
      || sourceChanged(before,candidate,report)) delete report.calculatedReport
  }
}
const integer = (value: unknown,max=Number.MAX_SAFE_INTEGER): value is number => typeof value==='number'&&Number.isSafeInteger(value)&&value>=0&&value<=max
function scalarMap(value: unknown): value is Record<string,CellScalar> { return isRecord(value)&&Object.values(value).every(scalar) }
function memberMap(value: unknown): value is Record<string,CellScalar[]> { return isRecord(value)&&Object.values(value).every(item=>Array.isArray(item)&&item.every(scalar)) }
function axis(value: unknown): value is PivotAxisOutputEntry {
  return isRecord(value)&&integer(value.index)&&typeof value.level==='number'&&Number.isSafeInteger(value.level)&&value.level>=-1&&value.level<=256
    &&typeof value.kind==='string'&&['detail','header','collapsed','subtotal','grand-total'].includes(value.kind)
    &&Array.isArray(value.labels)&&value.labels.every(scalar)&&scalarMap(value.fieldFilters)&&memberMap(value.fieldMembers)
    &&(value.fieldId===undefined||typeof value.fieldId==='string')&&(value.valueFieldId===undefined||typeof value.valueFieldId==='string')
}
function resultMetadata(value: unknown): value is PivotWireReport {
  return isRecord(value)&&typeof value.id==='string'&&!!value.id.trim()
    &&(value.chartId===undefined||typeof value.chartId==='string'&&!!value.chartId.trim())
    &&integer(value.revision)&&integer(value.rows)&&integer(value.columns)&&integer(value.start)
    &&integer(value.headerRows)&&isRecord(value.numberFormats)&&Object.values(value.numberFormats).every(item=>typeof item==='string')
    &&isRecord(value.indentLevels)&&Object.values(value.indentLevels).every(item=>integer(item,255))
    &&Array.isArray(value.rowAxis)&&value.rowAxis.every(axis)&&Array.isArray(value.columnAxis)&&value.columnAxis.every(axis)
    &&isRecord(value.drillDownMap)&&Object.values(value.drillDownMap).every(entry=>isRecord(entry)&&typeof entry.valueFieldId==='string'
      &&scalarMap(entry.fieldFilters)&&(entry.fieldMembers===undefined||memberMap(entry.fieldMembers)))
}
export interface PivotCandidateContext { documentId:string; modelRevision:number; userId:string; assertCurrent():void; onlyChartId?:string; readOnly?:boolean;
  signal?:AbortSignal; timeoutMs?:number; onProgress?:(progress:ComputeProgress)=>void }
export async function prepareCandidatePivotReports(workbook:WorkbookModel,before:WorkbookModel,compute:Pick<OfficeComputeClient,'submit'|'memoryBudgetBytes'>,
  context:PivotCandidateContext):Promise<{changed:boolean;metrics?:ComputeMetrics}> {
  const requests=pendingPivotReports(before,workbook).filter(request=>context.onlyChartId===undefined||request.chartId===context.onlyChartId)
  if (!requests.length) return {changed:false}
  const check=()=>{ context.assertCurrent(); if(context.signal?.aborted) throw new ComputeError('COMPUTE_CANCELLED','透视计算已取消') }
  const owners=reports(workbook)
  const assertPermission = (report: PivotTableModel, request: PivotReportRequest) => {
    if (context.readOnly) {
      if (request.chartId === undefined) throw new ComputeError('COMPUTE_INVALID_INPUT','只读图表准备不能写入工作表透视报告')
      assertPivotReportReadPermission(workbook,report,context.userId)
    } else assertPivotReportEditPermission(workbook,report,context.userId)
  }
  for(const request of requests){ const report=owners.find(owner=>owner.report.id===request.id&&owner.chartId===request.chartId)?.report
    if(!report) throw new ComputeError('COMPUTE_STALE_RESULT','透视候选报告已移除');assertPermission(report,request) }
  // A bounded interaction path uses the same report planner and reduction
  // semantics. The conservative threshold is subject to end-to-end benchmarks.
  const smallSourceCells = requests.reduce((sum,request)=>sum+request.sourceRows*request.sourceColumns,0)
  const smallOutputBound = requests.reduce((sum,request)=>sum+(request.sourceRows+3)**2*Math.max(1,request.valueColumns),0)
  if (smallSourceCells <= 4096 && smallOutputBound <= 4096) {
    check()
    const prepared = requests.map(request=>{
      const report = owners.find(owner=>owner.report.id===request.id&&owner.chartId===request.chartId)!.report
      return { request, report, result: calculatePivotReport(workbook, report, { maxOutputCells: 4096 }) }
    })
    check()
    for (const item of prepared) {
      applyPivotCalculation(workbook,item.report,item.result,item.request.chartId===undefined?'worksheet':'data-only')
      // The detached result can extend beyond the previous footprint. Validate
      // its actual worksheet output before the candidate can be published.
      if (item.request.chartId === undefined) assertPermission(item.report,item.request)
    }
    synchronizeLinkedPivotChartReports(before,workbook); check()
    return {changed:true}
  }
  const budget=compute.memoryBudgetBytes, snapshot=await encodeFormulaWorkbook(workbook,budget,check), sourceCells=snapshot.values.length
  const task:PivotReportTask={kind:'pivotReport',snapshot,params:{sourceCells,snapshotBytes:formulaWorkbookByteLength(snapshot),reports:requests,maxOutputCells:1}}
  const base=estimatePivotMemory(task).estimatedPeakBytes-320
  task.params.maxOutputCells=Math.min(2_000_000,Math.floor((budget-base)/320))
  if(task.params.maxOutputCells<1) throw new ComputeError('COMPUTE_MEMORY_LIMIT','透视源和当前工作簿超过计算预算')
  check()
  const started=performance.now(), job=compute.submit(task,{documentId:context.documentId,modelRevision:context.modelRevision,ownership:'transfer',priority:'interactive',
    signal:context.signal,timeoutMs:context.timeoutMs,onProgress:context.onProgress})
  const result=await job.promise
  check()
  if(result.documentId!==context.documentId||result.modelRevision!==context.modelRevision||result.output.kind!=='pivotReport') throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH','透视结果与候选上下文不匹配')
  const output=result.output, decoded=await decodeFormulaValues(output.data,check,yieldFormulaHost)
  let envelope:unknown
  try { envelope=JSON.parse(new TextDecoder('utf-8',{fatal:true}).decode(output.detailsBytes)) }
  catch(error){ throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH','透视输出元数据无法解码',String(error)) }
  if(!isRecord(envelope)||envelope.version!==1||!Array.isArray(envelope.reports)||envelope.reports.length!==requests.length) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH','透视报告输出数量无效')
  const prepared:Array<{request:PivotReportRequest;result:PivotCalculationResult}>=[]
  let position=0
  for(let index=0;index<requests.length;index++){
    check();const request=requests[index]!, value=envelope.reports[index]
    if(!resultMetadata(value)||!isRecord(value)||value.id!==request.id||value.chartId!==request.chartId||value.revision!==request.revision
      ||!integer(value.rows)||!integer(value.columns)||value.start!==position||value.rows*value.columns>task.params.maxOutputCells
      ||value.headerRows>value.rows||position+value.rows*value.columns>decoded.length) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH','透视报告偏移、维度或身份无效')
    const matrix:CellScalar[][]=[]
    for(let row=0;row<value.rows;row++){
      const cells:CellScalar[]=[]
      for(let col=0;col<value.columns;col++){const cell=decoded[position++];if(!scalar(cell))throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH','透视结果包含无效标量');cells.push(cell)}
      matrix.push(cells);if(row%1024===0)await yieldFormulaHost()
    }
    if(new Set(value.rowAxis.map(entry=>entry.index)).size!==value.rowAxis.length||new Set(value.columnAxis.map(entry=>entry.index)).size!==value.columnAxis.length
      ||value.rowAxis.some(entry=>entry.index<value.headerRows||entry.index>=value.rows)||value.columnAxis.some(entry=>entry.index>=value.columns)) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH','透视坐标轴不属于完整输出矩阵')
    const report = owners.find(owner=>owner.report.id===request.id&&owner.chartId===request.chartId)!.report
    const fieldIds = new Set(report.fields.map(field=>field.id)), valueIds = new Set(report.fields.filter(field=>field.area==='value').map(field=>field.id))
    const coordinate = (key: string) => {
      const match = /^(0|[1-9]\d*):(0|[1-9]\d*)$/.exec(key)
      return !!match && integer(Number(match[1]), value.rows-1) && integer(Number(match[2]), value.columns-1)
    }
    const fields = (map: Record<string, unknown>) => Object.keys(map).every(id=>fieldIds.has(id))
    if (![value.numberFormats, value.indentLevels, value.drillDownMap].every(map=>Object.keys(map).every(coordinate))
      || [...value.rowAxis,...value.columnAxis].some(entry=>entry.fieldId!==undefined&&!fieldIds.has(entry.fieldId)
        ||entry.valueFieldId!==undefined&&!valueIds.has(entry.valueFieldId)||!fields(entry.fieldFilters)||!fields(entry.fieldMembers))
      ||Object.values(value.drillDownMap).some(entry=>!valueIds.has(entry.valueFieldId)||!fields(entry.fieldFilters)
        ||entry.fieldMembers!==undefined&&!fields(entry.fieldMembers))) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH','透视元数据包含未归属的坐标或字段')
    prepared.push({request,result:{values:matrix,headerRows:value.headerRows,numberFormats:value.numberFormats,indentLevels:value.indentLevels,
      rowAxis:value.rowAxis,columnAxis:value.columnAxis,drillDownMap:value.drillDownMap}})
  }
  if(position!==decoded.length) throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH','透视输出包含未归属的数值')
  check()
  for(const item of prepared){const report=owners.find(owner=>owner.report.id===item.request.id&&owner.chartId===item.request.chartId)?.report
    if(!report||report.revision!==item.request.revision)throw new ComputeError('COMPUTE_STALE_RESULT','透视候选版本已更改')
    assertPermission(report,item.request)
    applyPivotCalculation(workbook,report,item.result,item.request.chartId===undefined?'worksheet':'data-only')
    if (item.request.chartId === undefined) assertPermission(report,item.request)}
  synchronizeLinkedPivotChartReports(before,workbook)
  check()
  return {changed:true,metrics:{...result.metrics,totalMs:performance.now()-started}}
}
