import type { SpreadsheetCell } from '../domain/model.ts'
import { cloneModel } from '../domain/serialization.ts'
import { readFormulaReferenceArea } from '../features/formula/formula-reference-areas.ts'
import { record } from './validation.ts'

/** Only an actual one-cell native CSE anchor becomes a per-cell formula type.
 * Wider arrays retain their source and block lossy export until that full
 * editing model is mapped; they are never relabelled as single-cell arrays. */
export function normalizeWorkbookNativeFormula(raw: unknown, cell: Pick<SpreadsheetCell, 'row' | 'col' | 'formula'>): Record<string, unknown> {
  if (raw === undefined || raw === null) return {}
  const source = record(raw), attributes = record(source.attributes)
  if (source.type !== 'array' || typeof source.formula !== 'string' || source.formula !== cell.formula || typeof source.reference !== 'string'
    || source.attributes !== undefined && (source.attributes === null || typeof source.attributes !== 'object' || Array.isArray(source.attributes))
    || Object.entries(attributes).some(([key, value]) => !/^[A-Za-z_][A-Za-z0-9_.-]*$/.test(key) || typeof value !== 'string')
    || attributes.t !== undefined && attributes.t !== 'array' || attributes.ref !== undefined && attributes.ref !== source.reference) throw new TypeError('原生数组公式来源无效或不匹配当前公式。')
  const parsed = readFormulaReferenceArea(source.reference, 0)
  if (!parsed || parsed.end !== source.reference.length || parsed.area.external || parsed.area.threeDimensional || parsed.area.sheetName !== undefined
    || !['cell', 'rectangle'].includes(parsed.area.kind) || parsed.area.startRow !== cell.row || parsed.area.startColumn !== cell.col) throw new TypeError('原生数组公式范围或锚点无效。')
  if (parsed.area.startRow !== parsed.area.endRow || parsed.area.startColumn !== parsed.area.endColumn) return { unresolvedNativeFormula: cloneModel(source) }
  const { t: _type, ref: _reference, ...properties } = attributes
  return { nativeFormula: { type: 'array', formula: cell.formula, ...(Object.keys(properties).length ? { attributes: cloneModel(properties) } : {}) } }
}
