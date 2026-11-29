import type { SheetDrawingShapeDTO } from '../../domain/sheet-drawings.ts'
import type { DrawCommand } from '../../rendering/contracts.ts'
import { GRID_HEADER_HEIGHT, GRID_HEADER_WIDTH } from '../../rendering/spreadsheet/layout.ts'
import { SheetPrintError } from './sheet-print-model.ts'

const color = (value: unknown, fallback: string): string => typeof value === 'string' ? value : value && typeof value === 'object' && 'color' in value && typeof value.color === 'string' ? value.color : fallback
/** Native paths retain curves and holes. Presets use their actual outlines;
 * unsupported presets fail visibly instead of printing a replacement rectangle. */
function shapePath(shape: SheetDrawingShapeDTO): { path: Path2D; view: { left: number; top: number; width: number; height: number } } {
  if (shape.source.kind === 'path') {
    if (shape.source.path.length > 1_000_000) throw new SheetPrintError('SHEET_PRINT_LIMIT', '形状路径超过打印预算。')
    return { path: new Path2D(shape.source.path), view: shape.source.viewBox }
  }
  const path = new Path2D(), preset = shape.source.preset.replace(/[-_ ]/g, '').toLowerCase(), w = 100, h = 100
  const polygon = (points: number[][]) => { path.moveTo(points[0]![0]!, points[0]![1]!); for (const point of points.slice(1)) path.lineTo(point[0]!, point[1]!); path.closePath() }
  if (['rect', 'rectangle', 'textbox', 'text'].includes(preset)) path.rect(0, 0, w, h)
  else if (['ellipse', 'oval', 'circle'].includes(preset)) path.ellipse(50, 50, 50, 50, 0, 0, Math.PI * 2)
  else if (['roundrect', 'roundedrectangle'].includes(preset)) { path.moveTo(12, 0); path.lineTo(88, 0); path.quadraticCurveTo(100, 0, 100, 12); path.lineTo(100, 88); path.quadraticCurveTo(100, 100, 88, 100); path.lineTo(12, 100); path.quadraticCurveTo(0, 100, 0, 88); path.lineTo(0, 12); path.quadraticCurveTo(0, 0, 12, 0); path.closePath() }
  else if (preset === 'line') { path.moveTo(0, 0); path.lineTo(100, 100) }
  else if (preset === 'triangle') polygon([[50, 0], [100, 100], [0, 100]])
  else if (preset === 'rttriangle') polygon([[0, 0], [100, 100], [0, 100]])
  else if (preset === 'diamond') polygon([[50, 0], [100, 50], [50, 100], [0, 50]])
  else if (preset === 'parallelogram') polygon([[25, 0], [100, 0], [75, 100], [0, 100]])
  else if (preset === 'trapezoid') polygon([[25, 0], [75, 0], [100, 100], [0, 100]])
  else if (preset === 'rightarrow') polygon([[0, 25], [60, 25], [60, 0], [100, 50], [60, 100], [60, 75], [0, 75]])
  else if (preset === 'leftarrow') polygon([[100, 25], [40, 25], [40, 0], [0, 50], [40, 100], [40, 75], [100, 75]])
  else if (preset === 'uparrow') polygon([[25, 100], [25, 40], [0, 40], [50, 0], [100, 40], [75, 40], [75, 100]])
  else if (preset === 'downarrow') polygon([[25, 0], [25, 60], [0, 60], [50, 100], [100, 60], [75, 60], [75, 0]])
  else if (preset === 'leftrightarrow') polygon([[0, 50], [25, 0], [25, 30], [75, 30], [75, 0], [100, 50], [75, 100], [75, 70], [25, 70], [25, 100]])
  else if (preset === 'chevron') polygon([[0, 0], [65, 0], [100, 50], [65, 100], [0, 100], [35, 50]])
  else if (preset === 'plus') polygon([[35, 0], [65, 0], [65, 35], [100, 35], [100, 65], [65, 65], [65, 100], [35, 100], [35, 65], [0, 65], [0, 35], [35, 35]])
  else if (/^(?:pentagon|hexagon|heptagon|octagon|decagon|dodecagon|star(?:4|5|6|7|8|10|12|16|24|32))$/.test(preset)) {
    const star = preset.startsWith('star'), count = star ? Number(preset.slice(4)) : ({ pentagon: 5, hexagon: 6, heptagon: 7, octagon: 8, decagon: 10, dodecagon: 12 } as Record<string, number>)[preset]!
    polygon(Array.from({ length: count * (star ? 2 : 1) }, (_, index) => { const angle = index * Math.PI * 2 / (count * (star ? 2 : 1)) - Math.PI / 2, radius = star && index % 2 ? 22 : 50; return [50 + Math.cos(angle) * radius, 50 + Math.sin(angle) * radius] }))
  } else throw new SheetPrintError('SHEET_PRINT_SHAPE_PRESET', `打印形状预设尚未接入：${shape.source.preset}。作者数据已保留。`)
  if (Object.keys(shape.source.adjustments ?? {}).length) throw new SheetPrintError('SHEET_PRINT_SHAPE_ADJUSTMENT', '此形状含自定义调整点，需接入调整几何后打印；作者数据已保留。')
  return { path, view: { left: 0, top: 0, width: w, height: h } }
}
export function prepareSheetPrintShape(shape: SheetDrawingShapeDTO, maxWorkingBytes: number): { canvas: HTMLCanvasElement; command: DrawCommand; bytes: number } {
  const { width, height, matrix } = shape.geometry, { path, view } = shapePath(shape), ratio = 2,
    pixelWidth = Math.ceil(width * ratio), pixelHeight = Math.ceil(height * ratio), bytes = pixelWidth * pixelHeight * 4
  if (![width, height, view.width, view.height].every(value => Number.isFinite(value) && value > 0) || pixelWidth > 16384 || pixelHeight > 16384 || !Number.isSafeInteger(bytes) || bytes > maxWorkingBytes) throw new SheetPrintError('SHEET_PRINT_LIMIT', '形状光栅超过打印预算。')
  const canvas = document.createElement('canvas'); canvas.width = pixelWidth; canvas.height = pixelHeight
  try {
    const context = canvas.getContext('2d'); if (!context) throw new SheetPrintError('SHEET_PRINT_CANVAS', '无法绘制形状。')
    const style = shape.style ?? {}, fill = color(style.fill ?? style.background, '#ffffff'), stroke = color(style.stroke ?? style.color, '#1f2937')
    context.scale(pixelWidth / view.width, pixelHeight / view.height); context.translate(-view.left, -view.top)
    context.globalAlpha = typeof style.opacity === 'number' ? Math.max(0, Math.min(1, style.opacity)) : 1
    context.fillStyle = fill; context.strokeStyle = stroke; context.lineWidth = typeof style.strokeWidth === 'number' ? style.strokeWidth * view.width / width : view.width / width
    if (fill !== 'none') context.fill(path)
    if (stroke !== 'none' && style.strokeWidth !== 0) context.stroke(path)
    context.setTransform(pixelWidth / width, 0, 0, pixelHeight / height, 0, 0)
    if (shape.text?.content) {
      const textStyle = shape.text.style ?? {}, fontSize = typeof textStyle.fontSize === 'number' ? textStyle.fontSize : 13
      context.font = `${textStyle.italic ? 'italic ' : ''}${textStyle.bold ? 'bold ' : ''}${fontSize}px ${typeof textStyle.fontFamily === 'string' ? textStyle.fontFamily : 'Arial'}`
      context.fillStyle = color(textStyle.color, '#1f2937'); context.textBaseline = 'top'; context.textAlign = 'left'
      const lines: string[] = []; for (const paragraph of shape.text.content.split(/\r?\n/)) { let line = ''; for (const char of paragraph) { if (line && context.measureText(line + char).width > width - 12) { lines.push(line); line = '' }; line += char }; lines.push(line) }
      lines.forEach((line, index) => context.fillText(line, 6, 6 + index * fontSize * 1.25, Math.max(1, width - 12)))
    }
    return { canvas, bytes, command: { kind: 'image', source: canvas, x: 0, y: 0, width, height,
      matrix: { ...matrix, e: matrix.e + GRID_HEADER_WIDTH, f: matrix.f + GRID_HEADER_HEIGHT }, drawingRef: { kind: 'shape', id: shape.id } } }
  } catch (error) { canvas.width = canvas.height = 1; throw error }
}
