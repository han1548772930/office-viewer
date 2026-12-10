import { describe, expect, it } from 'vitest'
import { zoomPercentToPosition, zoomPositionToPercent } from '../src/domain/zoom-slider.ts'
import { PDF_MIN_VIEW_PERCENT } from '../src/features/pdf/pdf-view-input.ts'

// Reference: Univer 1.6.3 packages/ui/src/views/slider/Slider.tsx
// getSliderOffset / getValueByClientX / getRoundedSliderValue (resetPoint = 100).
function univerOffset(value: number, min: number, max: number, reset = 100) {
  if (value <= reset) return (value - min) * (50 / (reset - min))
  return reset * 0.5 + ((value - reset) / (max - reset)) * 50
}
function univerValue(ratio: number, min: number, max: number, reset = 100) {
  const raw = ratio <= 0.5 ? min + ratio * (reset - min) * 2 : reset + (ratio - 0.5) * (max - reset) * 2
  return Math.ceil(Math.min(Math.max(raw, min), max))
}

describe('zoom slider 100% midpoint mapping (Univer Slider.tsx)', () => {
  const min = PDF_MIN_VIEW_PERCENT, max = 400

  it('places 100% at the rail midpoint and the bounds at the ends', () => {
    expect(zoomPercentToPosition(100, min, max)).toBe(50)
    expect(zoomPercentToPosition(min, min, max)).toBe(0)
    expect(zoomPercentToPosition(max, min, max)).toBe(100)
    expect(zoomPercentToPosition(55, min, max)).toBeCloseTo(25)
    expect(zoomPercentToPosition(250, min, max)).toBeCloseTo(75)
  })

  it('clamps out-of-range and non-finite percentages', () => {
    expect(zoomPercentToPosition(1, min, max)).toBe(0)
    expect(zoomPercentToPosition(9999, min, max)).toBe(100)
    expect(zoomPercentToPosition(Number.NaN, min, max)).toBe(50)
  })

  it('maps positions back with upward rounding like getRoundedSliderValue', () => {
    expect(zoomPositionToPercent(50, min, max)).toBe(100)
    expect(zoomPositionToPercent(0, min, max)).toBe(min)
    expect(zoomPositionToPercent(100, min, max)).toBe(max)
    expect(zoomPositionToPercent(50.1, min, max)).toBe(101)
    expect(zoomPositionToPercent(-10, min, max)).toBe(min)
    expect(zoomPositionToPercent(200, min, max)).toBe(max)
    expect(zoomPositionToPercent(Number.NaN, min, max)).toBe(100)
  })

  it('matches the Univer reference offset for every whole percentage', () => {
    for (let p = min; p <= max; p++) expect(zoomPercentToPosition(p, min, max)).toBeCloseTo(univerOffset(p, min, max), 9)
  })

  it('matches the Univer reference value at sampled rail positions', () => {
    for (let i = 0; i <= 116; i++) {
      const ratio = i / 116
      const expected = univerValue(ratio, min, max)
      const actual = zoomPositionToPercent(ratio * 100, min, max)
      // The local epsilon only suppresses float noise; it may lower a noisy ceil by at most 1.
      expect(expected - actual).toBeGreaterThanOrEqual(0)
      expect(expected - actual).toBeLessThanOrEqual(1)
    }
  })

  it('round-trips every whole percentage through the rail position', () => {
    for (let p = min; p <= max; p++) expect(zoomPositionToPercent(zoomPercentToPosition(p, min, max), min, max)).toBe(p)
  })
})
