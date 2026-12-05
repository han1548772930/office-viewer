import type { SheetCellPattern } from '../domain/sheet-cell-pattern-fill.ts'

export const SHEET_PATTERN_TILE_SIZE = 8
const maskAt = (name: SheetCellPattern, x: number, y: number): boolean => {
  const down = (x - y) & 7, up = (x + y) & 7
  switch (name) {
    case 'mediumGray': return (x + y) % 2 === 0
    case 'darkGray': return x % 2 !== 1 || y % 2 !== 1
    case 'lightGray': return x % 2 === 0 && y % 2 === 0
    case 'gray125': return x % 4 === (y % 4) && y % 2 === 0
    case 'gray0625': return x % 4 === 0 && y % 4 === 0
    case 'darkHorizontal': return y % 4 < 2
    case 'darkVertical': return x % 4 < 2
    case 'darkDown': return down % 4 < 2
    case 'darkUp': return up % 4 < 2
    case 'darkGrid': return x % 4 < 2 || y % 4 < 2
    case 'darkTrellis': return down % 4 < 2 || up % 4 < 2
    case 'lightHorizontal': return y % 4 === 0
    case 'lightVertical': return x % 4 === 0
    case 'lightDown': return down % 4 === 0
    case 'lightUp': return up % 4 === 0
    case 'lightGrid': return x % 4 === 0 || y % 4 === 0
    case 'lightTrellis': return down % 4 === 0 || up % 4 === 0
  }
}

/** The same small repeating mask is used by Canvas2D and WebGPU. */
export function sheetPatternTile(name: SheetCellPattern): Uint8Array {
  const size = SHEET_PATTERN_TILE_SIZE
  const tile = new Uint8Array(size * size)
  for (let y = 0; y < size; y++) for (let x = 0; x < size; x++) tile[y * size + x] = Number(maskAt(name, x, y)) * 255
  return tile
}
