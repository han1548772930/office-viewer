import type { OfficeStudio } from './office-studio.ts'
import { nativeFormulaHidden } from '../features/sheet-protection/sheet-native-capabilities.ts'
import type { WorkbookModel } from '../domain/model.ts'
import type { FormulaDependencyGraph, FormulaReference, FormulaRangeReference } from '../features/formula/formula-types.ts'
import { sheetFormulaHostPolicy } from '../features/sheet-workbench/sheet-formula-policy.ts'
import { yieldFormulaHost } from '../compute/formula-workbook-codec.ts'
import { ComputeError } from '../compute/errors.ts'
import type { FormulaUnitRange, IFormulaDependencyTreeFullJson, IFormulaDependencyTreeJson, IFormulaDependentsAndInRangeResults } from './formula-public-contract.ts'

interface GraphSource { id: string; workbook: WorkbookModel; graph: FormulaDependencyGraph; check(): void }
interface Snapshot { trees: IFormulaDependencyTreeJson[]; byAddress: Map<string, IFormulaDependencyTreeJson>; check(): void }
const addressKey = (unitId: string, sheetId: string, row: number, column: number) => `${unitId}\u0000${sheetId}!${row}:${column}`
function invalid(message: string): never { throw new ComputeError('COMPUTE_INVALID_INPUT', message) }
function deadline(timeout: number): () => number {
  if (!Number.isFinite(timeout) || timeout <= 0 || timeout > 2_147_483_647) invalid('公式查询超时无效。')
  const end = performance.now() + timeout
  return () => { const remaining = end - performance.now(); if (remaining <= 0) throw new ComputeError('COMPUTE_TIMEOUT', '公式依赖查询超时。'); return remaining }
}
function ranges(value: FormulaUnitRange[]): FormulaUnitRange[] {
  if (!Array.isArray(value) || value.length > 250_000) invalid('公式查询范围无效。')
  return value.map(item => {
    if (!item || typeof item.unitId !== 'string' || !item.unitId.trim() || typeof item.sheetId !== 'string' || !item.sheetId.trim() || !item.range) invalid('公式查询缺少工作簿或工作表。')
    const range = item.range
    for (const key of ['startRow', 'endRow', 'startColumn', 'endColumn'] as const) if (!Number.isSafeInteger(range[key]) || range[key] < 0
      || range[key] >= (key.endsWith('Row') ? 1_048_576 : 16_384)) invalid('公式查询坐标无效。')
    if (range.startRow > range.endRow || range.startColumn > range.endColumn) invalid('公式查询范围方向无效。')
    return { unitId: item.unitId, sheetId: item.sheetId, range: { ...range } }
  })
}
const intersects = (first: FormulaUnitRange, second: FormulaUnitRange): boolean => first.unitId === second.unitId && first.sheetId === second.sheetId
  && first.range.startRow <= second.range.endRow && first.range.endRow >= second.range.startRow
  && first.range.startColumn <= second.range.endColumn && first.range.endColumn >= second.range.startColumn
function referenceRange(unitId: string, ownerSheetId: string, workbook: WorkbookModel, reference: FormulaReference | FormulaRangeReference): FormulaUnitRange | undefined {
  const sheet = reference.sheetName ? workbook.sheets.find(sheet => sheet.name.toLocaleLowerCase() === reference.sheetName!.toLocaleLowerCase())
    : workbook.sheets.find(sheet => sheet.id === ownerSheetId)
  if (!sheet) return undefined
  const first = reference.kind === 'cell' ? reference : reference.start, last = reference.kind === 'cell' ? reference : reference.end
  return { unitId, sheetId: sheet.id, range: { startRow: Math.min(first.row, last.row), endRow: Math.max(first.row, last.row),
    startColumn: Math.min(first.column, last.column), endColumn: Math.max(first.column, last.column) } }
}

/** JSON facade over accepted Worker candidate graphs. It visits graph entries
 * and sparse edges, and never rebuilds a graph from all author cells. */
export class FormulaPublicQueryService {
  private readonly studio: OfficeStudio;
  constructor(studio: OfficeStudio) {
    this.studio = studio;
    }
  private async sources(unitIds: string[], remaining: () => number): Promise<GraphSource[]> {
    const studio = this.studio, userId = studio.currentUserId, region = studio.regionalSettings.region.value
    const sources: GraphSource[] = []
    for (const id of [...new Set(unitIds)]) {
      if (!studio.getWorkbookModel(id)) continue
      if (!studio.readWorkbookFormulaGraph(id)) {
        studio.executeFormulaCalculation(id)
        await studio.waitForWorkbookFormulas(id, { timeoutMs: remaining() })
      }
      const graph = studio.readWorkbookFormulaGraph(id), workbook = studio.getWorkbookModel(id)
      if (!graph || !workbook) throw new ComputeError('COMPUTE_STALE_RESULT', '工作簿没有当前公式依赖结果。')
      const revision = studio.getWorkbookRevision(id), history = studio.editor.history.captureSavepoint(id), owner = studio.editor.history.units[id]
      const check = () => {
        remaining()
        if (studio.isDisposed || studio.currentUserId !== userId || studio.regionalSettings.region.value !== region || !studio.getWorkbookModel(id)
          || studio.getWorkbookRevision(id) !== revision || studio.editor.history.units[id] !== owner
          || studio.editor.history.captureSavepoint(id).generation !== history.generation || studio.editor.history.captureSavepoint(id).revision !== history.revision) {
          throw new ComputeError('COMPUTE_STALE_RESULT', '公式查询期间工作簿、历史、用户或区域设置已变化。')
        }
      }
      check(); sources.push({ id, workbook, graph, check })
    }
    return sources
  }
  private async snapshot(unitIds: string[], timeout: number): Promise<Snapshot> {
    const remaining = deadline(timeout), sources = await this.sources(unitIds, remaining)
    const trees: IFormulaDependencyTreeJson[] = [], byAddress = new Map<string, IFormulaDependencyTreeJson>(), graphKeys = new Map<string, Map<string, IFormulaDependencyTreeJson>>()
    const policy = sheetFormulaHostPolicy(this.studio.currentUserId)
    let work = 0
    const pause = async () => { if (++work % 256 === 0) { await yieldFormulaHost(); for (const source of sources) source.check() } }
    for (const source of sources) {
      const nodes = new Map<string, IFormulaDependencyTreeJson>(); graphKeys.set(source.id, nodes)
      const sheets = new Map(source.workbook.sheets.map(sheet => [sheet.id, sheet]))
      for (const [key, references] of source.graph.dependencies) {
        const separator = key.lastIndexOf('!'), sheetId = key.slice(0, separator), coordinates = key.slice(separator + 1).split(':')
        const row = Number(coordinates[0]), column = Number(coordinates[1]), sheet = sheets.get(sheetId), cell = sheet?.cells[`${row}:${column}`]
        if (!sheet || !cell?.formula || policy.canReadCell?.(sheet, row, column) === false || nativeFormulaHidden(source.workbook, sheet, row, column)) { await pause(); continue }
        const rangeList: FormulaUnitRange[] = [], seen = new Set<string>()
        for (const reference of references) {
          const range = referenceRange(source.id, sheetId, source.workbook, reference)
          if (range) { const signature = `${range.sheetId}:${range.range.startRow}:${range.range.endRow}:${range.range.startColumn}:${range.range.endColumn}`
            if (!seen.has(signature)) { seen.add(signature); rangeList.push(range) } }
          await pause()
        }
        const tree: IFormulaDependencyTreeJson = { treeId: trees.length + 1, formula: cell.formula, row, column, unitId: source.id, subUnitId: sheetId,
          refOffsetX: 0, refOffsetY: 0, rangeList, refTreeId: undefined, formulaId: undefined, featureId: undefined, type: 0, children: [], parents: [] }
        trees.push(tree); nodes.set(key, tree); byAddress.set(addressKey(source.id, sheetId, row, column), tree)
        await pause()
      }
    }
    for (const source of sources) {
      const nodes = graphKeys.get(source.id)!
      for (const [target, dependents] of source.graph.dependents) {
        const child = nodes.get(target)
        if (child) for (const dependent of dependents) {
          const parent = nodes.get(dependent)
          if (parent) { if (!child.parents.includes(parent.treeId)) child.parents.push(parent.treeId); if (!parent.children.includes(child.treeId)) parent.children.push(child.treeId) }
          await pause()
        }
        await pause()
      }
      source.check()
    }
    for (const source of sources) source.check()
    return { trees, byAddress, check: () => { remaining(); for (const source of sources) source.check() } }
  }
  async all(timeout = 30_000): Promise<IFormulaDependencyTreeJson[]> { return (await this.snapshot(this.studio.getWorkbookIds(), timeout)).trees }
  async unit(unitId: string, timeout = 30_000): Promise<IFormulaDependencyTreeJson[]> {
    if (typeof unitId !== 'string' || !unitId.trim()) invalid('公式查询工作簿标识无效。')
    return (await this.snapshot([unitId], timeout)).trees
  }
  async cell(param: { unitId: string; sheetId: string; row: number; column: number }, timeout = 30_000): Promise<IFormulaDependencyTreeFullJson | undefined> {
    const query = ranges([{ unitId: param?.unitId, sheetId: param?.sheetId, range: { startRow: param?.row, endRow: param?.row, startColumn: param?.column, endColumn: param?.column } }])[0]!
    const snapshot = await this.snapshot([query.unitId], timeout), tree = snapshot.byAddress.get(addressKey(query.unitId, query.sheetId, param.row, param.column))
    if (!tree) return undefined
    const byId = new Map(snapshot.trees.map(tree => [tree.treeId, tree]))
    return { ...tree, parents: tree.parents.map(id => byId.get(id)!).filter(Boolean), children: tree.children.map(id => byId.get(id)!).filter(Boolean) }
  }
  async range(value: FormulaUnitRange[], timeout = 30_000): Promise<IFormulaDependentsAndInRangeResults> {
    const queries = ranges(value), snapshot = await this.snapshot(queries.map(range => range.unitId), timeout)
    const policy = sheetFormulaHostPolicy(this.studio.currentUserId)
    for (const query of queries) {
      const sheet = this.studio.getWorkbookModel(query.unitId)?.sheets.find(sheet => sheet.id === query.sheetId)
      if (sheet && policy.canReadRange?.(sheet, { startRow: query.range.startRow, endRow: query.range.endRow, startCol: query.range.startColumn, endCol: query.range.endColumn }) === false) {
        throw new Error('当前用户无权读取所查询的公式范围。')
      }
    }
    const dependents: IFormulaDependencyTreeJson[] = [], inRanges: IFormulaDependencyTreeJson[] = []
    const grouped = new Map<string, FormulaUnitRange[]>()
    for (const query of queries) { const key = `${query.unitId}\u0000${query.sheetId}`, entries = grouped.get(key) ?? []; entries.push(query); grouped.set(key, entries) }
    let work = 0
    const pause = async () => { if (++work % 256 === 0) { await yieldFormulaHost(); snapshot.check() } }
    for (const tree of snapshot.trees) {
      let dependent = false
      for (const range of tree.rangeList) {
        for (const query of grouped.get(`${range.unitId}\u0000${range.sheetId}`) ?? []) {
          if (intersects(query, range)) { dependent = true; break }
          await pause()
        }
        if (dependent) break
        await pause()
      }
      if (dependent) dependents.push(tree)
      for (const query of grouped.get(`${tree.unitId}\u0000${tree.subUnitId}`) ?? []) {
        if (tree.row >= query.range.startRow && tree.row <= query.range.endRow && tree.column >= query.range.startColumn && tree.column <= query.range.endColumn) { inRanges.push(tree); break }
        await pause()
      }
      await pause()
    }
    snapshot.check()
    return { dependents, inRanges }
  }
}
