import type { CellScalar, SpreadsheetCell } from '../../domain/model.ts'
import { cloneModel } from '../../domain/serialization.ts'
import { equivalentModelData } from '../../platform/commands/model-equivalence.ts'
import { readFormulaSpillOwner } from './formula-spill.ts'

export const FORMULA_DERIVED_METADATA_KEYS = ['formulaError', 'formulaSpill', 'formulaSpillBlocked', 'formulaSpillOwner',
  'formulaHyperlink', 'formulaImage', 'formulaPresentation', 'chartDependencyDateSource'] as const

/** Detached-view provenance; it is never persisted as a workbook cell field. */
export interface FormulaCellCacheSource {
  formula: string | null
  value: CellScalar
  dataType?: string
  cachedDataType?: string | null
  metadata?: Record<string, unknown>
}

export function formulaDerivedMetadata(metadata: Record<string, unknown> | null | undefined): Record<string, unknown> | undefined {
  const result: Record<string, unknown> = {}
  for (const key of FORMULA_DERIVED_METADATA_KEYS) if (metadata && Object.hasOwn(metadata, key) && metadata[key] !== undefined) result[key] = cloneModel(metadata[key])
  return Object.keys(result).length ? result : undefined
}

export function formulaCellCacheSource(cell: SpreadsheetCell): FormulaCellCacheSource | undefined {
  if (!cell.formula && !readFormulaSpillOwner(cell)) return undefined
  return { formula: cell.formula, value: cell.value, dataType: cell.dataType, cachedDataType: cell.cachedDataType,
    metadata: formulaDerivedMetadata(cell.metadata) }
}

export function formulaCellCacheMatches(source: FormulaCellCacheSource | undefined,
  cell: Pick<FormulaCellCacheSource, 'formula' | 'value' | 'dataType' | 'cachedDataType'>,
  metadata: Record<string, unknown> | null | undefined): boolean {
  return !!source && source.formula === cell.formula && Object.is(source.value, cell.value)
    && source.dataType === cell.dataType && source.cachedDataType === cell.cachedDataType
    && equivalentModelData(source.metadata, formulaDerivedMetadata(metadata))
}
