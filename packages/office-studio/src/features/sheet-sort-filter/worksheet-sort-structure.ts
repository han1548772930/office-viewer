import type { CellRange, SheetWorksheetSortState } from '../../domain/model.ts'

/** A native sort ref cannot represent disjoint regions or partially surviving key bands. */
export function transformWorksheetSortState(
  source: SheetWorksheetSortState | undefined, transform: (range: CellRange) => CellRange[],
): SheetWorksheetSortState | undefined {
  if (!source) return undefined
  const ranges = transform(source.range), range = ranges[0]
  if (ranges.length !== 1 || !range) return undefined
  const horizontal = source.orientation === 'leftToRight'
  const criteria = source.criteria.flatMap(key => {
    const bands = transform(horizontal ? { ...source.range, startRow: key.column, endRow: key.column }
      : { ...source.range, startCol: key.column, endCol: key.column })
    const band = bands[0]
    if (bands.length !== 1 || !band) return []
    if (horizontal) {
      if (band.startRow !== band.endRow || band.startRow < range.startRow || band.startRow > range.endRow
        || band.startCol !== range.startCol || band.endCol !== range.endCol) return []
      return [{ ...key, column: band.startRow }]
    }
    if (band.startCol !== band.endCol || band.startCol < range.startCol || band.startCol > range.endCol
      || band.startRow !== range.startRow || band.endRow !== range.endRow) return []
    return [{ ...key, column: band.startCol }]
  })
  return criteria.length ? { ...source, range, criteria } : undefined
}
