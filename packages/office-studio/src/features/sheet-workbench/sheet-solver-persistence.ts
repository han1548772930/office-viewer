import type { WorkbookModel } from '../../domain/model.ts'
import type { SolverOptions } from '../../compute/solver-protocol.ts'
import { validateSolverOptions } from '../../compute/solver-protocol.ts'
import { readFormulaDefinedNames } from '../formula/formula-defined-names.ts'
import { solverFormOptions, solverReference, type SolverForm } from './sheet-solver-form.ts'

const managed = (name: string) => /^(?:solver_(?:ver|est|nwt|opt|typ|val|adj|neg|eng|num|pre|scl|tim|itr)|solver_(?:lhs|rhs|rel)\d+)$/i.test(name)
const expression = (value: string | undefined) => value?.replace(/^=/, '').trim()

/** Remove the managed model in one scope; unrelated and unknown names survive. */
export function clearSheetSolverSettings(workbook: WorkbookModel, sheetId: string): void {
  const replaced = new Set(readFormulaDefinedNames(workbook).filter(name => name.owner === sheetId && managed(name.name)).map(name => name.record))
  for (const metadata of [workbook.metadata, ...workbook.sheets.map(sheet => sheet.metadata)]) {
    if (!metadata) continue
    for (const key of ['definedNames', 'localDefinedNames']) {
      const values = metadata[key]
      if (Array.isArray(values)) metadata[key] = values.filter(value => !replaced.has(value))
    }
  }
}

/** Read worksheet-local solver_* names through the same identity and expression
 * rules used by formulas and the XLSX writer. Names remain the sole persisted
 * source, so rename/structural reference transforms also reach Solver settings. */
export function readSheetSolverSettings(workbook: WorkbookModel, sheetId: string): SolverOptions | undefined {
  const names = readFormulaDefinedNames(workbook).filter(name => name.owner === sheetId && managed(name.name))
  if (!names.length) return undefined
  const values = new Map<string, string>()
  for (const name of names) {
    const value = expression(name.expression)
    if (value === undefined) throw new TypeError('导入的规划求解名称缺少表达式。')
    const key = name.name.toLowerCase()
    if (values.has(key) && values.get(key) !== value) throw new TypeError('同一工作表存在冲突的规划求解参数。')
    values.set(key, value)
  }
  const number = (key: string, fallback: number) => { const text = values.get(key)
    if (text === undefined) return fallback
    if (!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(text)) throw new TypeError(`规划求解参数 ${key} 不是有限数值。`)
    const value = Number(text); if (!Number.isFinite(value)) throw new TypeError('规划求解参数数值溢出。'); return value
  }
  if (number('solver_eng', 2) !== 2) throw new TypeError('导入的规划求解使用其他算法。保留原参数，可重置并改用 Simplex LP。')
  const optimize = number('solver_typ', 1), count = number('solver_num', 0), nonNegative = number('solver_neg', 1), scaling = number('solver_scl', 2)
  if (![1,2].includes(nonNegative) || ![1,2].includes(scaling)) throw new TypeError('导入的规划求解开关参数无效。')
  if (![1,2,3].includes(optimize) || !Number.isSafeInteger(count) || count < 0 || count > 10_000) throw new TypeError('导入的规划求解目标或约束数量无效。')
  const form: SolverForm = { objectiveReference: values.get('solver_opt') ?? '', changingReference: values.get('solver_adj') ?? '',
    optimize: optimize === 1 ? 'max' : optimize === 2 ? 'min' : 'value', targetValue: number('solver_val', 0), constraints: [],
    nonNegative: nonNegative === 1, precision: number('solver_pre', 1e-6), automaticScaling: scaling === 1,
    maxIterations: Math.min(1_000_000, number('solver_itr', 1000)), maxTimeSeconds: Math.min(86_400, number('solver_tim', 120)) }
  for (let index = 1; index <= count; index++) {
    const relation = number(`solver_rel${index}`, 0)
    if (![1,2,3].includes(relation)) throw new TypeError('导入的规划求解包含整数、二进制或其他约束。保留原参数，可重置并编辑线性约束。')
    form.constraints.push({ left: values.get(`solver_lhs${index}`) ?? '', relation: relation === 1 ? '<=' : relation === 2 ? '=' : '>=',
      right: values.get(`solver_rhs${index}`) ?? '' })
  }
  // Native union references are optionally enclosed in parentheses.
  if (form.changingReference.startsWith('(') && form.changingReference.endsWith(')')) form.changingReference = form.changingReference.slice(1,-1)
  return solverFormOptions(workbook, sheetId, form)
}

/** Update only the managed local Solver names, preserving unrelated names and
 * imported extension options. Caller owns the detached transaction candidate. */
export function writeSheetSolverSettings(workbook: WorkbookModel, options: SolverOptions): void {
  validateSolverOptions(options)
  const sheetId = options.objective.sheetId, sheet = workbook.sheets.find(sheet => sheet.id === sheetId)
  if (!sheet) throw new RangeError('规划求解参数所属工作表不存在。')
  const existing = readFormulaDefinedNames(workbook), replaced = new Set(existing.filter(name => name.owner === sheetId && managed(name.name)).map(name => name.record))
  const reference = (address: SolverOptions['objective']) => solverReference(workbook, address).replace(/!([A-Z]+)(\d+)$/, (_match, column: string, row: string) => `!$${column}$${row}`)
  const definitions: Record<string, unknown>[] = []
  const add = (name: string, refersTo: string | number | boolean) => definitions.push({ name, refersTo: String(refersTo), sheetId, hidden: true })
  add('solver_ver', 3); add('solver_est', 1); add('solver_nwt', 1); add('solver_eng', 2)
  add('solver_opt', reference(options.objective)); add('solver_adj', options.changingCells.map(reference).join(','))
  add('solver_typ', options.optimize === 'max' ? 1 : options.optimize === 'min' ? 2 : 3); add('solver_val', options.targetValue)
  add('solver_neg', options.nonNegative ? 1 : 2); add('solver_pre', options.precision); add('solver_scl', options.automaticScaling ? 1 : 2)
  add('solver_tim', options.maxTimeSeconds); add('solver_itr', options.maxIterations); add('solver_num', options.constraints.length)
  options.constraints.forEach((entry, index) => {
    add(`solver_lhs${index + 1}`, reference(entry.left)); add(`solver_rel${index + 1}`, entry.relation === '<=' ? 1 : entry.relation === '=' ? 2 : 3)
    add(`solver_rhs${index + 1}`, typeof entry.right === 'number' ? entry.right : reference(entry.right))
  })
  if (existing.length - replaced.size + definitions.length > 8192) throw new RangeError('规划求解参数与已有定义名称合计超出工作簿名称预算。')
  for (const metadata of [workbook.metadata, ...workbook.sheets.map(sheet => sheet.metadata)]) {
    if (!metadata) continue
    for (const key of ['definedNames', 'localDefinedNames']) {
      const values = metadata[key]
      if (Array.isArray(values)) metadata[key] = values.filter(value => !replaced.has(value))
    }
  }
  sheet.metadata = { ...sheet.metadata, localDefinedNames: [...(Array.isArray(sheet.metadata?.localDefinedNames) ? sheet.metadata.localDefinedNames : []), ...definitions] }
}
