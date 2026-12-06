import type { CellRange, SpreadsheetSheet, WorkbookModel } from '../../domain/model.ts'
import { parseFormula } from '../formula/formula-parser.ts'
import { bindFormulaReferences } from '../formula/formula-reference-binding.ts'
import { indexFormulaDefinedNames } from '../formula/formula-defined-names.ts'
import { formulaHasArrayShape } from '../formula/formula-engine.ts'
import { readFormulaImportSource } from '../formula/formula-import-context.ts'
import { readFormulaSpillOwner } from '../formula/formula-spill.ts'
import type { FormulaCellAddress, FormulaEvaluationOptions, FormulaNode } from '../formula/formula-types.ts'

interface Affinity { varying: boolean; numeric: boolean; scalar: boolean; dependencies?: bigint }
interface Scope { sheet: SpreadsheetSheet; address: FormulaCellAddress; lexical: ReadonlyMap<string, Affinity> }
export interface SolverAffinityOptions extends Pick<FormulaEvaluationOptions, 'canReadCell' | 'canReadRange' | 'customFunctions'> {
  maxWork: number
  checkpoint(): Promise<void>
}
export type SolverAffinityResult = { proven: true; dependencies: number[][] } | { proven: false; reason: string; cell?: FormulaCellAddress }
class UnprovenAffinity extends Error {}
const constant: Affinity = { varying: false, numeric: false, scalar: true }
const numericConstant: Affinity = { varying: false, numeric: true, scalar: true }
const variable: Affinity = { varying: true, numeric: true, scalar: true }
// At most 200 variables: one compact bitset per cached dependency certificate.
const dependencies = (values: readonly Affinity[]) => values.reduce((mask, value) => mask | (value.dependencies ?? 0n), 0n)
const contains = (range: CellRange, row: number, column: number) => row >= range.startRow && row <= range.endRow && column >= range.startCol && column <= range.endCol

/** A conservative structural certificate over the authoritative formula AST.
 * It computes no formula values or coefficients. Unsupported dependencies are
 * reported as unproven, never promoted to linear by a finite set of probes.
 * Every range is scanned sparsely, including blank changing cells. */
export async function proveSolverAffinity(workbook: WorkbookModel, changing: readonly FormulaCellAddress[],
  roots: readonly FormulaCellAddress[], options: SolverAffinityOptions): Promise<SolverAffinityResult> {
  const names = indexFormulaDefinedNames(workbook), byId = new Map(workbook.sheets.map(sheet => [sheet.id, sheet]))
  const byName = new Map(workbook.sheets.map(sheet => [sheet.name.toLowerCase(), sheet]))
  const key = (address: FormulaCellAddress) => JSON.stringify([address.sheetId, address.row, address.column])
  const variables = new Set(changing.map(key)), cache = new Map<string, Affinity>(), active = new Set<string>()
  const variableIndices = new Map(changing.map((address, index) => [key(address), index]))
  const custom = new Set(options.customFunctions?.map(entry => entry.name.toUpperCase()))
  const spillCandidates = new Map<string, Array<{ row: number; column: number }>>()
  let work = 0, depth = 0, root: FormulaCellAddress | undefined
  const tick = async () => {
    if (++work > options.maxWork) throw new UnprovenAffinity('公式依赖分析超过任务预算。')
    if (work % 128 === 0) await options.checkpoint()
  }
  const fail = (reason: string): never => { throw new UnprovenAffinity(reason) }
  function bound(formula: string, sheet: SpreadsheetSheet, address: FormulaCellAddress): FormulaNode {
    work += formula.length
    if (work > options.maxWork) return fail('公式文本与依赖分析超过任务预算。')
    try { return bindFormulaReferences(parseFormula(formula), workbook, sheet, names, address) }
    catch { return fail('公式或名称无法完成结构分析。') }
  }
  async function spills(sheet: SpreadsheetSheet): Promise<Array<{ row: number; column: number }>> {
    const found = spillCandidates.get(sheet.id)
    if (found) return found
    const candidates: Array<{ row: number; column: number }> = []
    for (const id in sheet.cells) {
      await tick()
      const [row, column] = id.split(':').map(Number)
      if (row !== undefined && column !== undefined && options.canReadCell?.(sheet, row, column) === false) {
        candidates.push({ row, column }); continue
      }
      const cell = sheet.cells[id]!
      if (!cell.formula) continue
      // No protected formula text is parsed for an advisory spill footprint.
      let potential: boolean
      try { potential = formulaHasArrayShape(bound(cell.formula, sheet, { sheetId: sheet.id, row: cell.row, column: cell.col })) }
      catch (error) { if (work > options.maxWork) throw error; potential = true }
      if (potential) {
        candidates.push({ row: cell.row, column: cell.col })
      }
    }
    spillCandidates.set(sheet.id, candidates)
    return candidates
  }
  async function checkSpills(sheet: SpreadsheetSheet, range: CellRange, own?: FormulaCellAddress): Promise<void> {
    for (const candidate of await spills(sheet)) {
      await tick()
      if (own?.sheetId === sheet.id && candidate.row === own.row && candidate.column === own.column) continue
      if (candidate.row <= range.endRow && candidate.column <= range.endCol) fail('引用可能包含动态数组结果，尚不能证明其范围和线性关系固定。')
    }
  }
  async function cell(address: FormulaCellAddress): Promise<Affinity> {
    await tick()
    const sheet = byId.get(address.sheetId)
    if (!sheet || options.canReadCell?.(sheet, address.row, address.column) === false) return fail('公式依赖不存在或没有读取权限。')
    const identity = key(address)
    if (variables.has(identity)) return { ...variable, dependencies: 1n << BigInt(variableIndices.get(identity)!) }
    const previous = cache.get(identity)
    if (previous) return previous
    if (active.has(identity)) return fail('循环依赖不能作为线性模型的结构证明。')
    if (++depth > 256) { depth--; return fail('公式依赖深度超过结构分析预算。') }
    active.add(identity)
    try {
      const source = sheet.cells[`${address.row}:${address.column}`]
      if (readFormulaSpillOwner(source)) return fail('动态数组子单元格尚不能独立证明线性关系。')
      // Existing/new spill results can replace an apparently constant blank.
      if (!source?.formula && (source?.value === undefined || source.value === null || source.value === '')) {
        await checkSpills(sheet, { startRow: address.row, endRow: address.row, startCol: address.column, endCol: address.column })
      }
      if (source && readFormulaImportSource(source)) return fail('跨日期系统的导入公式还需要保留其日历转换证明。')
      const result = source?.formula ? await node(bound(source.formula, sheet, address), { sheet, address, lexical: new Map() })
        : typeof source?.value === 'number' ? numericConstant : constant
      cache.set(identity, result)
      return result
    } finally { active.delete(identity); depth-- }
  }
  async function node(value: FormulaNode, scope: Scope): Promise<Affinity> {
    await tick()
    if (++depth > 256) { depth--; return fail('公式表达式深度超过结构分析预算。') }
    try { return await inspect(value, scope) } finally { depth-- }
  }
  async function inspect(value: FormulaNode, scope: Scope): Promise<Affinity> {
    switch (value.kind) {
      case 'literal': return typeof value.value === 'number' ? numericConstant : constant
      case 'error': return fail('公式包含错误引用或无法展开的名称。')
      case 'name': return scope.lexical.get(value.name.toUpperCase()) ?? fail('词法名称未绑定。')
      case 'structured': return fail('结构化引用未能绑定到实际区域。')
      case 'reference': {
        const sheet = value.reference.sheetName ? byName.get(value.reference.sheetName.toLowerCase()) : scope.sheet
        return sheet ? cell({ sheetId: sheet.id, row: value.reference.row, column: value.reference.column }) : fail('公式引用工作表不存在。')
      }
      case 'range': {
        const reference = value.reference, sheet = reference.sheetName ? byName.get(reference.sheetName.toLowerCase()) : scope.sheet
        if (!sheet) return fail('公式引用工作表不存在。')
        const range = { startRow: Math.min(reference.start.row, reference.end.row), endRow: Math.max(reference.start.row, reference.end.row),
          startCol: Math.min(reference.start.column, reference.end.column), endCol: Math.max(reference.start.column, reference.end.column) }
        if (options.canReadRange?.(sheet, range) === false) return fail('公式依赖区域没有读取权限。')
        await checkSpills(sheet, range, scope.address)
        let varying = changing.some(address => address.sheetId === sheet.id && contains(range, address.row, address.column))
        let referenced = changing.reduce((mask, address, index) => address.sheetId === sheet.id && contains(range, address.row, address.column)
          ? mask | (1n << BigInt(index)) : mask, 0n)
        for (const id in sheet.cells) {
          await tick()
          const [row, column] = id.split(':').map(Number)
          if (row === undefined || column === undefined || !contains(range, row, column)) continue
          if (options.canReadCell?.(sheet, row, column) === false) return fail('公式依赖区域没有读取权限。')
          const source = sheet.cells[id]!
          if (!contains(range, source.row, source.col)) continue
          const result = await cell({ sheetId: sheet.id, row: source.row, column: source.col })
          if (result.varying && !result.numeric) return fail('区域内可变结果的数值类型尚未固定。')
          varying ||= result.varying
          referenced |= result.dependencies ?? 0n
        }
        return { varying, numeric: false, scalar: range.startRow === range.endRow && range.startCol === range.endCol, dependencies: referenced }
      }
      case 'unary': {
        const operand = await node(value.operand, scope)
        return { ...operand, numeric: value.operator === '@' ? operand.numeric : true, scalar: value.operator === '@' || operand.scalar }
      }
      case 'binary': {
        if (value.operator === ':') return fail('动态区域端点尚不能证明固定依赖。')
        const left = await node(value.left, scope), right = await node(value.right, scope), varying = left.varying || right.varying
        if (left.numeric && right.numeric && left.scalar && right.scalar
          && (value.operator === '-' && JSON.stringify(value.left) === JSON.stringify(value.right)
            || value.operator === '*' && (value.left.kind === 'literal' && value.left.value === 0
              || value.right.kind === 'literal' && value.right.value === 0))) return numericConstant
        if (varying && !(['+', '-'].includes(value.operator) || value.operator === '*' && !(left.varying && right.varying)
          || value.operator === '/' && !right.varying
          || value.operator === '^' && value.right.kind === 'literal' && value.right.value === 1)) {
          return fail('运算符依赖可变单元格，尚不能证明全域仿射。')
        }
        return { varying, numeric: !['&', '=', '<>', '<', '>', '<=', '>='].includes(value.operator), scalar: left.scalar && right.scalar, dependencies: dependencies([left, right]) }
      }
      case 'array': {
        let varying = false
        const entries: Affinity[] = []
        for (const row of value.rows) for (const entry of row) { const result = await node(entry, scope); varying ||= result.varying; entries.push(result) }
        return { varying, numeric: false, scalar: value.rows.length === 1 && value.rows[0]?.length === 1, dependencies: dependencies(entries) }
      }
      case 'invocation': case 'spill': return fail('LAMBDA 调用或动态溢出尚没有线性结构证明。')
      case 'function': {
        const name = value.name
        if (custom.has(name)) return fail('自定义函数尚未提供可验证的线性结构。')
        if (name === 'LET') {
          if (value.arguments.length < 3 || value.arguments.length % 2 !== 1) return fail('LET 参数无效。')
          const lexical = new Map(scope.lexical)
          for (let index = 0; index < value.arguments.length - 1; index += 2) {
            const parameter = value.arguments[index]!
            if (parameter.kind !== 'name' || parameter.sheetName) return fail('LET 名称无效。')
            lexical.set(parameter.name.toUpperCase(), await node(value.arguments[index + 1]!, { ...scope, lexical }))
          }
          return node(value.arguments.at(-1)!, { ...scope, lexical })
        }
        const allowed = ['SUM', 'SUMPRODUCT', 'AVERAGE', 'MIN', 'MAX', 'ABS', 'ROUND', 'ROUNDUP', 'ROUNDDOWN', 'INT', 'TRUNC', 'SQRT', 'POWER',
          'IF', 'AND', 'OR', 'NOT', 'SIN', 'COS', 'TAN', 'EXP', 'LN', 'LOG', 'LOG10', 'PI']
        if (!allowed.includes(name)) return fail(`函数 ${name} 尚没有线性结构证明。`)
        const args: Affinity[] = []
        for (const argument of value.arguments) args.push(await node(argument, scope))
        const varying = args.some(argument => argument.varying)
        if (name === 'IF') {
          if (args[0]?.varying) return fail('IF 分支条件依赖可变单元格。')
          const branches = args.slice(1)
          if (varying && branches.some(branch => !branch.numeric)) return fail('IF 可变结果的数值类型尚未固定。')
          return { varying, numeric: branches.length === 2 && branches.every(branch => branch.numeric), scalar: args.every(argument => argument.scalar), dependencies: dependencies(args) }
        }
        if (varying && !(name === 'SUM' || name === 'AVERAGE' || name === 'SUMPRODUCT' && args.filter(argument => argument.varying).length <= 1)) {
          return fail(`函数 ${name} 依赖可变单元格，尚不能证明全域仿射。`)
        }
        return { varying, numeric: !['AND', 'OR', 'NOT'].includes(name),
          scalar: ['SUM', 'SUMPRODUCT', 'AVERAGE', 'MIN', 'MAX'].includes(name) || args.every(argument => argument.scalar), dependencies: dependencies(args) }
      }
    }
  }
  try {
    await options.checkpoint()
    const rootDependencies: number[][] = []
    for (root of roots) {
      const result = await cell(root)
      if (!result.scalar) return fail('目标或约束必须有可证明固定的标量结果。')
      rootDependencies.push(changing.flatMap((_, index) => ((result.dependencies ?? 0n) & (1n << BigInt(index))) !== 0n ? [index] : []))
    }
    return { proven: true, dependencies: rootDependencies }
  } catch (error) {
    if (!(error instanceof UnprovenAffinity)) throw error
    return { proven: false, reason: error.message, ...(root ? { cell: { ...root } } : {}) }
  }
}
