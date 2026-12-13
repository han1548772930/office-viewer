import type { DocumentDrawingChartDTO } from '../../../domain/document-charts'

export interface ChartReference {
  formula: string
  fields: number[]
  seriesField: number
  kind: 'header' | 'points' | 'levels'
  seriesName?: string
  implicitSize?: boolean
}

interface BubbleGroup {
  name: string
  header: number
  errors: Set<number>
  implicitSize?: boolean
  bound: Set<number>
  oldRows: number[]
  offset: number
  length: number
}

// Native bubble charts share X/Y/size columns. The generated series identity
// remains stable even when two series have the same displayed header.
export function bubbleReferenceGroups(chart: DocumentDrawingChartDTO, references: ChartReference[]) {
  const mapping = chart.type === 'bubble' ? chart.options?.mapping?.bubble : undefined
  if (mapping?.seriesIndex == null) {
    return references.some(item => item.seriesName !== undefined || item.implicitSize !== undefined) ? null : undefined
  }
  const { xIndex, yIndex, sizeIndex, seriesIndex } = mapping
  if (sizeIndex === undefined || chart.categoryField !== xIndex || chart.valueFields.length !== 1
    || chart.valueFields[0] !== yIndex) return null
  const coordinates = [xIndex, yIndex, sizeIndex]
  const used = new Set<number>()
  function reserve(field: number | undefined): field is number {
    if (field === undefined || !Number.isSafeInteger(field) || field < 0 || field >= chart.data.fields.length
      || used.has(field)) return false
    used.add(field)
    return true
  }
  if (![...coordinates, seriesIndex].every(reserve)) return null
  const groups = new Map<string, BubbleGroup>()
  for (const { name, style } of chart.options?.namedSeries ?? []) {
    if (!name || groups.has(name) || !reserve(style.nameField)) return null
    groups.set(name, { name, header: style.nameField, errors: new Set(), bound: new Set(), oldRows: [], offset: 0, length: 0 })
  }
  for (const error of chart.options?.errorBars ?? []) {
    if (error.valueType !== 'cust') continue
    const group = error.seriesName && groups.get(error.seriesName)
    if (!group || error.seriesIndex !== yIndex) return null
    for (const field of [error.plusIndex, error.minusIndex]) {
      if (field === undefined) continue
      if (!reserve(field)) return null
      group.errors.add(field)
    }
  }
  for (const reference of references) {
    const group = reference.seriesName && groups.get(reference.seriesName)
    const field = reference.fields[0]!
    if (!group || reference.seriesField !== yIndex || reference.kind === 'levels'
      || reference.implicitSize !== undefined && typeof reference.implicitSize !== 'boolean'
      || group.implicitSize !== undefined && group.implicitSize !== !!reference.implicitSize) return null
    group.implicitSize = !!reference.implicitSize
    if (reference.kind === 'header') {
      if (field !== group.header) return null
    } else {
      if (!coordinates.includes(field) && !group.errors.has(field) || group.implicitSize && field === sizeIndex) return null
      group.bound.add(field)
    }
  }
  return { groups, coordinates, seriesIndex, sizeIndex }
}

type BubblePlan = NonNullable<ReturnType<typeof bubbleReferenceGroups>>

export function* alignBubbleRows(chart: DocumentDrawingChartDTO, plan: BubblePlan,
  vectors: Array<{ reference: ChartReference; length: number }>) {
  const { groups, coordinates, seriesIndex, sizeIndex } = plan
  for (const [row, record] of chart.data.records.entries()) {
    const owner = record[seriesIndex]
    const group = typeof owner === 'string' && groups.get(owner)
    if (!group) throw new RangeError('图表气泡数据的系列身份已改变。')
    group.oldRows.push(row)
    if ((row + 1) % 4096 === 0) yield
  }
  for (const { reference, length } of vectors) {
    if (reference.kind !== 'points' || !coordinates.includes(reference.fields[0]!)) continue
    const group = groups.get(reference.seriesName!)!
    group.length = Math.max(group.length, length)
  }
  let count = 0
  for (const group of groups.values()) {
    // Preserve literal vectors. Custom error bars never create extra points.
    if (coordinates.some(field => !group.bound.has(field) && !(field === sizeIndex && group.implicitSize))) {
      group.length = Math.max(group.length, group.oldRows.length)
    }
    group.offset = count
    count += group.length
  }
  return count
}
