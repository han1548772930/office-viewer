import { DOMParser } from '@xmldom/xmldom'
import type { SparklineSpec } from '../../domain/model.ts'
import type { ExcelCellView } from '../../services/excelViewAdapter.ts'
import type { FormulaValue } from '../formula/formula-types.ts'
import { chartDateSerial } from '../charts/chart-date-axis.ts'
import { ComputeError } from '../../compute/errors.ts'
import { parseSparklineSource } from './sparkline-source.ts'
import { sparklineScalarValue } from './sparkline-sample-input.ts'

const X14 = 'http://schemas.microsoft.com/office/spreadsheetml/2009/9/main'
const XM = 'http://schemas.microsoft.com/office/excel/2006/main'
const dateAxes = new WeakMap<object, { groupXml: string; source: string; dateAxis: boolean }>()
/** Interpret only native author date metadata; never rewrite the retained group XML. */
export function readSparklineDateAxis(spec: SparklineSpec): { source: string; dateAxis: boolean } | undefined {
  const source = spec.officeSource
  if (!source) return undefined
  const cached = dateAxes.get(source)
  if (cached?.groupXml === source.groupXml) return cached.dateAxis ? cached : undefined
  if (source.groupXml.length > 128 * 1024 || /<!DOCTYPE|<!ENTITY/iu.test(source.groupXml)) throw new ComputeError('COMPUTE_INVALID_INPUT', '迷你图日期轴 XML 无效或超过预算。')
  let root
  try { root = new DOMParser({ onError: (_level, message) => { throw new Error(message) } }).parseFromString(source.groupXml, 'application/xml').documentElement }
  catch { throw new ComputeError('COMPUTE_INVALID_INPUT', '迷你图日期轴 XML 无效。') }
  if (!root || root.namespaceURI !== X14 || root.localName !== 'sparklineGroup') throw new ComputeError('COMPUTE_INVALID_INPUT', '迷你图日期轴的原生分组命名空间无效。')
  const raw = root.getAttribute('dateAxis')
  if (raw !== null && !['true', 'false', '1', '0'].includes(raw)) throw new ComputeError('COMPUTE_INVALID_INPUT', '迷你图日期轴开关无效。')
  const enabled = raw === 'true' || raw === '1', formulas: string[] = []
  for (let index = 0; index < root.childNodes.length; index++) {
    const node = root.childNodes.item(index)
    if (node?.nodeType === 1 && 'localName' in node && node.localName === 'f' && node.namespaceURI === XM) formulas.push(node.textContent ?? '')
  }
  if (enabled && formulas.length !== 1 || !enabled && formulas.length) throw new ComputeError('COMPUTE_INVALID_INPUT', '迷你图日期轴开关与原生日期范围不一致。')
  const value = { groupXml: source.groupXml, source: enabled ? formulas[0]!.trim() : '', dateAxis: enabled }
  if (enabled) parseSparklineSource(value.source)
  dateAxes.set(source, value)
  return enabled ? value : undefined
}
export function sparklineDateValue(cell: ExcelCellView | undefined, date1904 = false, override?: FormulaValue): number | null {
  const value = override === undefined ? sparklineScalarValue(cell) : override
  return value !== null && typeof value === 'object' || typeof value === 'boolean' ? null : chartDateSerial(value, date1904)
}

/** Finite dates on either side of zero must not overflow their normalized coordinate. */
export function sparklineDatePosition(value: number, minimum: number, maximum: number): number {
  if (minimum === maximum) return .5
  const width = maximum - minimum
  if (Number.isFinite(width)) return Math.min(1, Math.max(0, (value - minimum) / width))
  const scale = Math.max(Math.abs(minimum), Math.abs(maximum))
  return Math.min(1, Math.max(0, (value / scale - minimum / scale) / (maximum / scale - minimum / scale)))
}
