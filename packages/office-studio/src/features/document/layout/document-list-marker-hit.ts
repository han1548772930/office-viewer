import type { DocumentLayout, LayoutLine } from './document-layout-types'
import { verticalTablePosition } from './document-table-vertical'

/** Model-space layout already includes page, cell and story translations. */
export function documentListMarkerBounds(line: LayoutLine) {
  const style = line.markerStyle
  if (!style || (!line.marker && !style.picture) || line.checklist) return
  if (line.verticalBaseline != null) {
    const origin = style.x - line.x
    const limit = Math.max(origin + (style.width ?? 0), Math.min(line.height, origin + 36))
    const start = verticalTablePosition(line, line.bottomToTop ? limit : origin)
    const end = verticalTablePosition(line, line.bottomToTop ? origin : limit)
    const x = Math.max(line.x, line.clip?.x ?? -Infinity), y = Math.max(start, line.clip?.y ?? -Infinity)
    const right = Math.min(line.x + line.width, line.clip ? line.clip.x + line.clip.width : Infinity)
    const bottom = Math.min(end, line.clip ? line.clip.y + line.clip.height : Infinity)
    if (right > x && bottom > y) return { x, y, width: right - x, height: bottom - y }
    return
  }
  const x = Math.max(style.x, line.clip?.x ?? -Infinity), y = Math.max(line.y, line.clip?.y ?? -Infinity)
  const right = Math.min(line.clip ? line.clip.x + line.clip.width : Infinity,
    Math.max(style.x + (style.width ?? 0), Math.min(line.x + line.width, style.x + 36)))
  const bottom = Math.min(line.y + line.height, line.clip ? line.clip.y + line.clip.height : Infinity)
  if (right > x && bottom > y) return { x, y, width: right - x, height: bottom - y }
}

export function hitDocumentListMarker(layout: Pick<DocumentLayout, 'lines'>, x: number, y: number) {
  for (const line of layout.lines) {
    if (line.repeatedHeader || line.verticalBaseline == null && (y < line.y || y >= line.y + line.height)) continue
    const rect = documentListMarkerBounds(line)
    if (rect && x >= rect.x && x < rect.x + rect.width && y >= rect.y && y < rect.y + rect.height) return line
  }
}

export function documentListMarkerHighlight(line: LayoutLine, kind: 'numbered' | 'bullet', scale: number) {
  const bounds = documentListMarkerBounds(line)
  if (!bounds) return
  if (line.verticalBaseline != null) {
    const height = Math.min(bounds.height * scale, Math.max(8, bounds.width * scale * (line.markerStyle?.picture || kind === 'bullet' ? 0.72 : 1.15)))
    return { ...bounds, y: bounds.y + (line.bottomToTop ? bounds.height - height / scale : 0), height: height / scale }
  }
  const width = Math.min(bounds.width * scale, Math.max(8, bounds.height * scale * (line.markerStyle?.picture || kind === 'bullet' ? 0.72 : 1.15)))
  return { ...bounds, width: width / scale }
}
