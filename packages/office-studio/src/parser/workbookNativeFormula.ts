import type { SpreadsheetCell } from '../domain/model.ts'
import { cloneModel } from '../domain/serialization.ts'
import { readFormulaReferenceArea } from '../features/formula/formula-reference-areas.ts'
import { record } from './validation.ts'

/** The real worksheet formula and metadata determine CSE vs. dynamic; unknown cm is not CSE. */
export function normalizeWorkbookNativeFormula(raw: unknown, cell: Pick<SpreadsheetCell, 'row' | 'col' | 'formula'>): Record<string, unknown> {
  if (raw === undefined || raw === null) return {}
  const source = record(raw), attributes = record(source.attributes)
  if (source.type !== 'array' || typeof source.formula !== 'string' || source.formula !== cell.formula || typeof source.reference !== 'string'
    || source.attributes !== undefined && (source.attributes === null || typeof source.attributes !== 'object' || Array.isArray(source.attributes))
    || Object.entries(attributes).some(([key, value]) => !/^[A-Za-z_][A-Za-z0-9_.-]*$/.test(key) || typeof value !== 'string')
    || source.cellMetadataIndex !== undefined && (typeof source.cellMetadataIndex !== 'number'
      || !Number.isSafeInteger(source.cellMetadataIndex) || source.cellMetadataIndex < 1 || source.cellMetadataIndex > 0xffff_ffff)
    || attributes.t !== undefined && attributes.t !== 'array' || attributes.ref !== undefined && attributes.ref !== source.reference) throw new TypeError('原生数组公式来源无效或不匹配当前公式。')
  const parsed = readFormulaReferenceArea(source.reference, 0)
  if (!parsed || parsed.end !== source.reference.length || parsed.area.external || parsed.area.threeDimensional || parsed.area.sheetName !== undefined
    || !['cell', 'rectangle'].includes(parsed.area.kind) || parsed.area.startRow !== cell.row || parsed.area.startColumn !== cell.col) throw new TypeError('原生数组公式范围或锚点无效。')
  const rows = parsed.area.endRow - parsed.area.startRow + 1, columns = parsed.area.endColumn - parsed.area.startColumn + 1
  if (rows < 1 || columns < 1) throw new TypeError('原生数组公式范围无效。')
  const dynamic = record(source.dynamicArray)
  if (source.dynamicArray !== undefined && (typeof dynamic.collapsed !== 'boolean' || source.cellMetadataIndex === undefined)) {
    throw new TypeError('ARRAY_SOURCE_INVALID: confirmed dynamic array requires XLSX cell metadata.')
  }
  const { t: _type, ref: _reference, ...properties } = attributes
  if (typeof dynamic.collapsed === 'boolean') return {
    nativeFormula: { type: 'array', formula: cell.formula, dynamic: { collapsed: dynamic.collapsed },
      ...(Object.keys(properties).length ? { attributes: cloneModel(properties) } : {}) },
    ...(rows > 1 || columns > 1 ? { formulaSpill: { version: 1, rows, columns } } : {}),
  }
  if (source.cellMetadataIndex !== undefined) return { unresolvedNativeFormula: { ...cloneModel(source), footprint: { rows, columns } } }
  return { nativeFormula: { type: 'array', formula: cell.formula, ...(rows > 1 || columns > 1 ? { fixed: { rows, columns } } : {}),
    ...(Object.keys(properties).length ? { attributes: cloneModel(properties) } : {}) } }
}
