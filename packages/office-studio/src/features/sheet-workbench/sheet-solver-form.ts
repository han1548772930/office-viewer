import type { WorkbookModel } from '../../domain/model.ts'
import type { FormulaCellAddress } from '../formula/formula-types.ts'
import { solverCellKey, validateSolverOptions, type SolverOptions } from '../../compute/solver-protocol.ts'
import { parseSheetA1Range, splitSheetA1Reference } from './sheet-a1-reference.ts'

export interface SolverConstraintForm { left: string; relation: '<=' | '=' | '>='; right: string }
export interface SolverForm extends Omit<SolverOptions, 'objective' | 'changingCells' | 'constraints'> {
  objectiveReference: string; changingReference: string; constraints: SolverConstraintForm[]
}
export function solverReference(workbook: WorkbookModel, cell: FormulaCellAddress): string {
  const sheet = workbook.sheets.find(sheet => sheet.id === cell.sheetId)
  if (!sheet) throw new Error('求解引用的工作表不存在。')
  let column = '', index = cell.column + 1
  while (index > 0) { index--; column = String.fromCharCode(65 + index % 26) + column; index = Math.floor(index / 26) }
  return `'${sheet.name.replaceAll("'", "''")}'!${column}${cell.row + 1}`
}
function splitReferences(input: string): string[] {
  const result: string[] = []; let quoted = false, start = 0
  for (let index = 0; index < input.length; index++) {
    if (input[index] === "'") { if (quoted && input[index + 1] === "'") index++; else quoted = !quoted }
    else if (!quoted && [',', ';', '\n'].includes(input[index]!)) { result.push(input.slice(start, index).trim()); start = index + 1 }
  }
  if (quoted) throw new TypeError('工作表引用引号未闭合。')
  result.push(input.slice(start).trim())
  if (result.some(value => !value)) throw new TypeError('单元格引用不能为空。')
  return result
}
export function solverFormOptions(workbook: WorkbookModel, sheetId: string, form: SolverForm): SolverOptions {
  const addresses = (text: string, maximum: number) => {
    const output: FormulaCellAddress[] = []
    for (const reference of splitReferences(text)) {
      const parsed = splitSheetA1Reference(reference), sheet = workbook.sheets.find(sheet => parsed.sheetName === undefined ? sheet.id === sheetId : sheet.name === parsed.sheetName)
      if (!sheet) throw new Error('指定工作表不存在。')
      const range = parseSheetA1Range(parsed.reference, sheet), count = (range.endRow - range.startRow + 1) * (range.endColumn - range.startColumn + 1)
      if (count + output.length > maximum) throw new RangeError(`求解范围最多允许 ${maximum} 个单元格。`)
      for (let row = range.startRow; row <= range.endRow; row++) for (let column = range.startColumn; column <= range.endColumn; column++) output.push({ sheetId: sheet.id, row, column })
    }
    return output
  }
  const constraints: SolverOptions['constraints'] = []
  for (const entry of form.constraints) {
    const left = addresses(entry.left, 10_000 - constraints.length), text = entry.right.trim()
    const constant = /^[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:e[+-]?\d+)?$/i.test(text) ? Number(text) : undefined
    const right = constant === undefined ? addresses(text, 10_000) : undefined
    if (right && right.length !== left.length) throw new RangeError('约束左右区域必须包含相同数量的单元格。')
    left.forEach((cell, index) => constraints.push({ left: cell, relation: entry.relation, right: constant ?? right![index]! }))
  }
  const { objectiveReference, changingReference, constraints: _rows, ...settings } = form
  const options: SolverOptions = { ...settings, objective: addresses(objectiveReference, 1)[0]!,
    changingCells: [...new Map(addresses(changingReference, 200).map(cell => [solverCellKey(cell), cell])).values()], constraints }
  validateSolverOptions(options); return options
}
export function solverOptionsForm(workbook: WorkbookModel, options: SolverOptions): SolverForm {
  validateSolverOptions(options)
  const { objective, changingCells, constraints, ...settings } = options
  return { ...settings, objectiveReference: solverReference(workbook, objective), changingReference: changingCells.map(cell => solverReference(workbook, cell)).join('; '),
    constraints: constraints.map(entry => ({ left: solverReference(workbook, entry.left), relation: entry.relation,
      right: typeof entry.right === 'number' ? String(entry.right) : solverReference(workbook, entry.right) })) }
}
