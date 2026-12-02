import type { DrawCommand } from '../../rendering/contracts'
import { measureSpreadsheetText } from '../../rendering/spreadsheet/text-metrics'
import { officeOleNameParts, officeOleOfficeType, type OfficeOleFile, type OfficeOleOccurrence } from '../../domain/office-ole-attachment'

const FONT = '12px Arial, "Microsoft YaHei", sans-serif'
type Measure = (text: string) => number
function prefix(value: string, width: number, measure: Measure): string {
  const points = Array.from(value)
  let low = 0, high = points.length
  while (low < high) {
    const middle = Math.ceil((low + high) / 2)
    if (measure(points.slice(0, middle).join('')) <= width) low = middle
    else high = middle - 1
  }
  return points.slice(0, low).join('')
}
function ellipsis(value: string, width: number, measure: Measure): string {
  if (measure(value) <= width) return value
  const parts = officeOleNameParts(value), suffix = parts.extension.length <= 12 ? parts.extension : ''
  if (measure('…' + suffix) > width) return measure('…') <= width ? '…' : ''
  return prefix(suffix ? parts.base : value, width - measure('…' + suffix), measure) + '…' + suffix
}
export function officeOleCaptionLines(value: string, width: number, maxLines: 1 | 2, measure: Measure): string[] {
  if (width <= 0) return []
  if (maxLines === 1 || measure(value) <= width) return [ellipsis(value, width, measure)]
  let first = prefix(value, width, measure)
  const parts = officeOleNameParts(value)
  if (parts.extension.length <= 12 && first.length > parts.base.length) first = parts.base
  const split = Math.max(first.lastIndexOf(' '), first.lastIndexOf('_'), first.lastIndexOf('-'))
  if (split > first.length / 2) first = first.slice(0, split + 1)
  if (!first) return [ellipsis(value, width, measure)]
  return [first.trimEnd(), ellipsis(value.slice(first.length).trimStart(), width, measure)]
}
function artwork(mime: string, name: string): { color: string; label: string } {
  const extension = officeOleNameParts(name).extension.toLowerCase(), type = officeOleOfficeType(mime)
  if (type === 1 || !mime && ['.doc', '.docx'].includes(extension)) return { color: '#2b579a', label: 'W' }
  if (type === 2 || !mime && ['.xls', '.xlsx'].includes(extension)) return { color: '#217346', label: 'X' }
  if (mime === 'application/pdf' || !mime && extension === '.pdf') return { color: '#c43e3e', label: 'PDF' }
  if (mime.startsWith('image/')) return { color: '#8064a2', label: 'IMG' }
  if (mime.includes('zip') || !mime && extension === '.zip') return { color: '#b8860b', label: 'ZIP' }
  return { color: '#68778a', label: '?' }
}
/** Built-in vectors and Canvas text use the host's existing affine geometry.
 * Original OLE presentation bitmaps are retained for Office IO, never loaded by this path. */
export function officeOleCanvasCommands(occurrence: OfficeOleOccurrence, width: number, height: number,
  file?: OfficeOleFile, textColor = '#1f2937', measure: Measure = text => measureSpreadsheetText(text, FONT)): DrawCommand[] {
  if (![width, height].every(Number.isFinite) || width <= 0 || height <= 0) return []
  const name = (occurrence.fileName ?? file?.name ?? '附件').slice(0, 2048).replace(/[\u0000-\u001f\u007f]/gu, '')
  const captionWidth = Math.max(0, Math.min(240, width - 8)), maxLines = height < 64 ? 1 : 2
  let lines = officeOleCaptionLines(name, captionWidth, maxLines, measure)
  if (occurrence.status === 'external-unavailable') lines = maxLines === 1
    ? [ellipsis('链接原文件不可用', captionWidth, measure)]
    : [ellipsis(name, captionWidth, measure), ellipsis('链接原文件不可用', captionWidth, measure)]
  const icon = Math.max(0, Math.min(width - 4, height - lines.length * 14.4 - 4))
  const top = Math.max(0, (height - icon - lines.length * 14.4 - 4) / 2), left = (width - icon) / 2
  const glyph = artwork(file?.mimeType ?? '', name), commands: DrawCommand[] = []
  const localClip = { x: 0, y: 0, width, height }
  if (icon > 0) {
    const points = [[.17,.03],[.65,.03],[.87,.25],[.87,.96],[.17,.96]].map(([x,y]) => ({ x: left + x! * icon, y: top + y! * icon }))
    commands.push({ kind: 'polygon', points, fill: glyph.color, localClip })
    commands.push({ kind: 'polygon', points: [[.65,.03],[.65,.25],[.87,.25]].map(([x,y]) => ({ x: left + x! * icon, y: top + y! * icon })), fill: '#dce7f5', localClip })
    commands.push({ kind: 'text', x: left + icon * .52, y: top + icon * .62, text: glyph.label,
      font: `bold ${icon * (glyph.label.length > 1 ? .2 : .4)}px Arial`, color: '#ffffff', align: 'center', baseline: 'middle', localClip })
  }
  for (const [index, line] of lines.entries()) commands.push({ kind: 'text', x: width / 2,
    y: top + icon + 16 + index * 14.4, text: line, font: FONT, align: 'center', baseline: 'alphabetic',
    color: occurrence.status === 'external-unavailable' && index === lines.length - 1 ? '#b35c00' : textColor, localClip })
  return commands
}
export function paintOfficeOleCanvas(context: CanvasRenderingContext2D, occurrence: OfficeOleOccurrence,
  width: number, height: number, file?: OfficeOleFile): void {
  const commands = officeOleCanvasCommands(occurrence, width, height, file, '#1f2937', value => {
    context.font = FONT; return context.measureText(value).width
  })
  context.save(); context.beginPath(); context.rect(0, 0, width, height); context.clip()
  try {
    for (const command of commands) {
      if (command.kind === 'polygon') {
        context.beginPath()
        for (const [index, point] of command.points.entries()) {
          if (index === 0) context.moveTo(point.x, point.y)
          else context.lineTo(point.x, point.y)
        }
        context.closePath(); context.fillStyle = command.fill; context.fill()
      } else if (command.kind === 'text') {
        context.font = command.font; context.fillStyle = command.color
        context.textAlign = command.align ?? 'left'; context.textBaseline = command.baseline ?? 'alphabetic'
        context.fillText(command.text, command.x, command.y)
      }
    }
  } finally { context.restore() }
}
