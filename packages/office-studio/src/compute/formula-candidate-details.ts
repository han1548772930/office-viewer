import type { WorkbookModel } from '../domain/model.ts'
import { ComputeError } from './errors.ts'
import { isRecord } from './protocol.ts'
import { yieldFormulaHost } from './formula-workbook-codec.ts'
import { hasFormulaExternalSheetId } from '../features/formula/formula-external-sources.ts'
import type { FormulaCellAddress, FormulaDependencyGraph, FormulaEngineDiagnostic, FormulaReference, FormulaRangeReference } from '../features/formula/formula-types.ts'

function failure(message: string): never { throw new ComputeError('COMPUTE_PROTOCOL_MISMATCH', message) }
const coordinate = (value: unknown, limit: number): value is number => Number.isSafeInteger(value) && Number(value) >= 0 && Number(value) < limit
function reference(value: unknown): value is FormulaReference {
  return isRecord(value) && value.kind === 'cell' && coordinate(value.row, 1_048_576) && coordinate(value.column, 16_384)
    && typeof value.absoluteRow === 'boolean' && typeof value.absoluteColumn === 'boolean'
    && (value.sheetName === undefined || typeof value.sheetName === 'string')
}
function dependency(value: unknown): value is FormulaReference | FormulaRangeReference {
  return reference(value) || isRecord(value) && value.kind === 'range' && reference(value.start) && reference(value.end)
    && (value.sheetName === undefined || typeof value.sheetName === 'string')
}
export async function readFormulaCandidateDetails(value: unknown, workbook: WorkbookModel,
  check: () => void = () => {}, yieldHost: () => Promise<void> = yieldFormulaHost): Promise<{ graph: FormulaDependencyGraph; diagnostics: FormulaEngineDiagnostic[] }> {
  if (!isRecord(value) || !Array.isArray(value.dependencies) || !Array.isArray(value.dependents)
    || !Array.isArray(value.diagnostics) || !Array.isArray(value.graphDiagnostics)) failure('公式依赖图或诊断结构无效')
  const sheets = new Map(workbook.sheets.map(sheet => [sheet.id, sheet]))
  const externalTargets = new Set<string>()
  const address = (value: unknown, formula = false): FormulaCellAddress => {
    if (!isRecord(value) || typeof value.sheetId !== 'string' || !coordinate(value.row, 1_048_576) || !coordinate(value.column, 16_384)) failure('公式依赖地址无效')
    const sheet = sheets.get(value.sheetId)
    if (formula && !sheet?.cells[`${value.row}:${value.column}`]?.formula) failure('公式依赖地址的工作表或作者公式无效')
    if (!sheet && !externalTargets.has(value.sheetId)) {
      if (!hasFormulaExternalSheetId(workbook, value.sheetId)) failure('公式依赖地址的工作表或作者公式无效')
      externalTargets.add(value.sheetId)
    }
    return { sheetId: value.sheetId, row: value.row as number, column: value.column as number }
  }
  const key = (value: unknown, formula = false): string => {
    if (typeof value !== 'string') failure('公式依赖键无效')
    const separator = value.lastIndexOf('!'), coordinates = /^(0|[1-9]\d*):(0|[1-9]\d*)$/.exec(value.slice(separator + 1))
    if (separator < 1 || !coordinates) failure('公式依赖键的坐标无效')
    address({ sheetId: value.slice(0, separator), row: Number(coordinates[1]), column: Number(coordinates[2]) }, formula)
    return value
  }
  const dependencies: FormulaDependencyGraph['dependencies'] = new Map(), dependents: FormulaDependencyGraph['dependents'] = new Map()
  let work = 0
  const checkpoint = async () => { check(); if (++work % 512 === 0) { await yieldHost(); check() } }
  for (const entry of value.dependencies) {
    if (!Array.isArray(entry) || entry.length !== 2 || !Array.isArray(entry[1])) failure('公式依赖条目无效')
    const owner = key(entry[0], true)
    if (dependencies.has(owner)) failure('公式依赖图包含重复作者键')
    const references: Array<FormulaReference | FormulaRangeReference> = []
    for (const source of entry[1]) { if (!dependency(source)) failure('公式直接或区域引用无效'); references.push(source); await checkpoint() }
    dependencies.set(owner, references); await checkpoint()
  }
  for (const entry of value.dependents) {
    if (!Array.isArray(entry) || entry.length !== 2 || !Array.isArray(entry[1])) failure('公式依赖者条目无效')
    const target = key(entry[0])
    if (dependents.has(target)) failure('公式依赖图包含重复目标键')
    const owners = new Set<string>()
    for (const value of entry[1]) { const owner = key(value, true); if (!dependencies.has(owner)) failure('公式依赖者未注册在作者图中'); owners.add(owner); await checkpoint() }
    dependents.set(target, owners); await checkpoint()
  }
  const diagnostics = async (values: unknown[]) => {
    const result: FormulaEngineDiagnostic[] = []
    for (const value of values) {
      if (!isRecord(value) || typeof value.code !== 'string' || typeof value.message !== 'string' || typeof value.formula !== 'string') failure('公式诊断的类型无效')
      if (value.iterations !== undefined && (!Number.isSafeInteger(value.iterations) || Number(value.iterations) < 0 || Number(value.iterations) > 32767)
        || value.converged !== undefined && typeof value.converged !== 'boolean' || value.groupId !== undefined && typeof value.groupId !== 'string') failure('公式迭代诊断无效')
      result.push({ code: value.code, message: value.message, formula: value.formula, cell: address(value.cell, true),
        ...(typeof value.iterations === 'number' ? { iterations: value.iterations } : {}),
        ...(typeof value.converged === 'boolean' ? { converged: value.converged } : {}), ...(typeof value.groupId === 'string' ? { groupId: value.groupId } : {}) }); await checkpoint()
    }
    return result
  }
  const calculatedDiagnostics = await diagnostics(value.diagnostics), graphDiagnostics = await diagnostics(value.graphDiagnostics)
  check()
  return { graph: { dependencies, dependents, diagnostics: graphDiagnostics }, diagnostics: calculatedDiagnostics }
}
