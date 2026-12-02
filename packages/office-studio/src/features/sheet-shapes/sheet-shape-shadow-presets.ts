import type { SheetShapeShadow } from '../../domain/sheet-shapes.ts'
import { chartColorChannels } from '../charts/chart-color.ts'

/** ECMA-376-1 §20.1.10.52: each preset supplies additional outer-shadow
 * parameters. Double/box presets retain both separately composited shadows. */
export function sheetShapePresetShadows(value?: SheetShapeShadow): SheetShapeShadow[] {
  if (!value) return []
  if (value.kind !== 'preset') return [value]
  if (!/^shdw(?:[1-9]|1\d|20)$/.test(value.preset ?? '')) throw new RangeError('未知 DrawingML 预设阴影。')
  const shadow: SheetShapeShadow = { ...value, kind: 'outer' }
  const preset = Number(value.preset!.slice(4))
  if ([3, 4, 7, 8, 11, 12, 15, 16, 19, 20].includes(preset)) {
    shadow.alignment = 'b'
    shadow.scaleY = [7, 8, 15, 16].includes(preset) ? -.5 : preset === 20 ? -1 : .5
    if (preset === 3) shadow.skewY = 40.89
    else if ([7, 11, 15].includes(preset)) shadow.skewX = 40.89
    else if ([4, 8, 12, 16].includes(preset)) shadow.skewX = -40.89
  } else if (preset === 9 || preset === 10) {
    shadow.alignment = preset === 9 ? 'tl' : 'br'
    shadow.scaleX = shadow.scaleY = preset === 9 ? .75 : 1.25
  }
  if (![13, 17, 18].includes(preset)) return [shadow]
  const [r, g, b, alpha] = chartColorChannels(shadow.color)
  const color = `rgba(${Math.round(Math.min(1, r + 102 / 255) * 255)},${Math.round(Math.min(1, g + 102 / 255) * 255)},${Math.round(Math.min(1, b + 102 / 255) * 255)},${alpha})`
  return [shadow, { ...shadow, color, ...(preset === 13 ? { distance: shadow.distance * 2 } : { angle: shadow.angle + 180 }) }]
}
