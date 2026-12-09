import { expect, it } from 'vitest'
import { sheetShiftWheelDistance } from '../src/components/spreadsheet/sheet-shift-wheel.ts'

it.each([
  [0, 4, 12],
  [-2, 0, -6],
  [8, -0.25, -0.75],
  [0, 0, 0],
])('maps Shift-wheel (%s, %s) to horizontal distance %s', (x, y, distance) => {
  expect(sheetShiftWheelDistance(x, y)).toBe(distance)
})
