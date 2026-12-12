import type { DocumentLayout, LayoutLine } from './document-layout-types'

/** Model-space layout already includes page, cell and story translations. */
export function documentListMarkerBounds(line: LayoutLine) {
  const style = line.markerStyle
  if (!style || (!line.marker && !style.picture) || line.checklist) return
  const x = Math.max(style.x, line.clip?.x ?? -Infinity), y = Math.max(line.y, line.clip?.y ?? -Infinity)
  const right = Math.min(line.clip ? line.clip.x + line.clip.width : Infinity,
    Math.max(style.x + (style.width ?? 0), Math.min(line.x + line.width, style.x + 36)))
  const bottom = Math.min(line.y + line.height, line.clip ? line.clip.y + line.clip.height : Infinity)
  if (right > x && bottom > y) return { x, y, width: right - x, height: bottom - y }
}

export function hitDocumentListMarker(layout: Pick<DocumentLayout, 'lines'>, x: number, y: number) {
  for (const line of layout.lines) {
    if (line.repeatedHeader || y < line.y || y >= line.y + line.height) continue
    const rect = documentListMarkerBounds(line)
    if (rect && x >= rect.x && x < rect.x + rect.width && y >= rect.y && y < rect.y + rect.height) return line
  }
}

export function documentListMarkerHighlight(line: LayoutLine, kind: 'numbered' | 'bullet', scale: number) {
  const bounds = documentListMarkerBounds(line)
  if (!bounds) return
  const width = Math.min(bounds.width * scale, Math.max(8, bounds.height * scale * (line.markerStyle?.picture || kind === 'bullet' ? 0.72 : 1.15)))
  return { ...bounds, width: width / scale }
}
