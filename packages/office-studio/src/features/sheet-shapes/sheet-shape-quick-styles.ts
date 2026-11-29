import type { SheetShapeData, SheetShapeFill, SheetShapeStroke } from '../../domain/sheet-shapes.ts'
import { normalizeSheetShapeData, SheetShapeError } from './sheet-shape-model.ts'

export interface SheetShapeQuickStyle { id: string; label: string; type: 'shape' | 'line' | 'text'; fill?: SheetShapeFill; stroke?: SheetShapeStroke; text?: { color: string; fontSize: number; bold: boolean } }
const palette = [
  ['black', '黑色', '#111827', '#000000', '#111827', '#F3F4F6', '#6B7280'], ['blue', '蓝色', '#4472C4', '#1F4E79', '#4472C4', '#EAF1FB', '#8FAADC'],
  ['orange', '橙色', '#ED7D31', '#C55A11', '#ED7D31', '#FBE5D6', '#F4B183'], ['gray', '灰色', '#A6A6A6', '#595959', '#808080', '#F2F2F2', '#BFBFBF'],
  ['yellow', '黄色', '#F2A900', '#BF9000', '#FFC000', '#FFF8DC', '#FFD966'], ['light-blue', '浅蓝色', '#5B9BD5', '#2E75B6', '#5B9BD5', '#EDF4FB', '#9DC3E6'],
  ['green', '绿色', '#70AD47', '#548235', '#70AD47', '#EDF7E6', '#A9D18E'],
] as const
const solid = (color: string): SheetShapeFill => ({ kind: 'solid', color, opacity: 1 }), line = (color: string, width = 2): SheetShapeStroke => ({ fill: solid(color), width, dash: 'solid' })
const shape = (id: string, label: string, fill: string, stroke: string): SheetShapeQuickStyle => ({ id, label, type: 'shape', fill: solid(fill), stroke: line(stroke) })
/** Fixed public quick-style configuration: 28 shape, 12 connector and 5 text
 * choices. All choices modify the actual style data in one content command. */
export const SHEET_SHAPE_QUICK_STYLES: readonly SheetShapeQuickStyle[] = [
  ...[['shape-white-black', '白底黑线', '#FFFFFF', '#111827'], ['shape-white-blue', '白底蓝线', '#FFFFFF', '#4472C4'], ['shape-white-orange', '白底橙线', '#FFFFFF', '#ED7D31'], ['shape-white-gray', '白底灰线', '#FFFFFF', '#A6A6A6'], ['shape-yellow-orange', '浅黄橙线', '#FFF2CC', '#F2A900'], ['shape-blue-blue', '浅蓝蓝线', '#DDEBF7', '#5B9BD5'], ['shape-green-green', '浅绿绿线', '#E2F0D9', '#70AD47']].map(([id, label, fill, stroke]) => shape(id!, label!, fill!, stroke!)),
  ...palette.map(([id, label, , , , fill, stroke]) => shape(`shape-soft-${id}`, `柔和${label}`, fill, stroke)),
  ...palette.map(([id, label, , dark, fill]) => shape(`shape-filled-${id}`, `${label}填充`, fill, dark)),
  ...palette.map(([id, label, accent, dark]) => shape(`shape-dark-${id}`, `深${label}`, dark, accent)),
  ...([['black', '黑色', '#111827', false, false], ['blue', '蓝色', '#4472C4', false, false], ['orange', '橙色', '#ED7D31', false, false], ['gray', '灰色', '#A6A6A6', false, false], ['blue', '蓝色', '#4472C4', false, true], ['green', '绿色', '#70AD47', true, true]] as const).map(([id, label, color, start, end]) => ({ id: `line-${id}-${start ? 'two-way-arrow' : end ? 'end-arrow' : 'solid'}`, label: `${label}${start ? '双向箭头' : end ? '箭头' : '实线'}`, type: 'line' as const, stroke: { ...line(color, 1.5), startArrow: { kind: start ? 'triangle' as const : 'none' as const, width: 'medium' as const, length: 'medium' as const }, endArrow: { kind: end ? 'triangle' as const : 'none' as const, width: 'medium' as const, length: 'medium' as const } } })),
  ...([['black', '黑色', '#111827', false, false], ['blue', '蓝色', '#4472C4', false, false], ['gray', '灰色', '#A6A6A6', false, false], ['blue', '蓝色', '#4472C4', false, true], ['gray', '灰色', '#A6A6A6', false, true], ['green', '绿色', '#70AD47', true, true]] as const).map(([id, label, color, start, end]) => ({ id: `line-${id}-dashed${start ? '-two-way-arrow' : end ? '-end-arrow' : ''}`, label: `${label}虚线${start ? '双向箭头' : end ? '箭头' : ''}`, type: 'line' as const, stroke: { ...line(color, 1.5), dash: 'dash' as const, startArrow: { kind: start ? 'triangle' as const : 'none' as const, width: 'medium' as const, length: 'medium' as const }, endArrow: { kind: end ? 'triangle' as const : 'none' as const, width: 'medium' as const, length: 'medium' as const } } })),
  { id: 'text-body-black', label: '黑色正文', type: 'text', text: { color: '#111827', fontSize: 18, bold: false } },
  { id: 'text-title-black', label: '黑色标题', type: 'text', text: { color: '#111827', fontSize: 32, bold: true } },
  { id: 'text-accent-blue', label: '蓝色强调', type: 'text', text: { color: '#4472C4', fontSize: 28, bold: true } },
  { id: 'text-accent-orange', label: '橙色强调', type: 'text', text: { color: '#ED7D31', fontSize: 28, bold: true } },
  { id: 'text-note-gray', label: '灰色注释', type: 'text', text: { color: '#6B7280', fontSize: 14, bold: false } },
]
export function applySheetShapeQuickStyle(data: SheetShapeData | undefined, id: string, type: SheetShapeQuickStyle['type']): SheetShapeData {
  const preset = SHEET_SHAPE_QUICK_STYLES.find(preset => preset.id === id && preset.type === type)
  if (!preset) throw new SheetShapeError('SHEET_SHAPE_QUICK_STYLE', '快速样式不存在或不适用于目标形状。')
  const next: SheetShapeData = { ...data ?? { version: 1 }, quickStyleId: id }
  if (preset.fill) next.fill = preset.fill
  if (preset.stroke) { next.stroke = { ...next.stroke, ...preset.stroke }; if (next.connector) next.connector = { ...next.connector, startArrow: preset.stroke.startArrow, endArrow: preset.stroke.endArrow } }
  if (preset.text) next.text = { ...next.text, text: next.text?.text ?? '', ...preset.text }
  return normalizeSheetShapeData(JSON.parse(JSON.stringify(next)))
}
