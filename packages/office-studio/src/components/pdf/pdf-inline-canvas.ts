import type { PdfContentMarkerLayout, PdfContentRecordLayout, PdfContentTextRunLayout } from '../../features/pdf/pdf-native-client.ts'
import type { DrawCommand, RenderRect, RenderScene } from '../../rendering/contracts.ts'
import { annotationHex } from './pdf-annotation-tools.ts'

type Segment = readonly [number, number, number, number]
export interface PdfInlineCaret { offset: number; line: number; affinity: 'leading' | 'trailing'; bounds: Segment }
interface Glyph { start: number; end: number; line: number; text: string; origin: readonly [number, number]; width: number; bounds: RenderRect; run: PdfContentTextRunLayout }
export interface PdfInlineCanvasGeometry {
  width: number; height: number; vertical: boolean; rtl: boolean
  glyphs: readonly Glyph[]; carets: readonly PdfInlineCaret[]; lines: ReadonlyMap<number, readonly PdfInlineCaret[]>
  markers: readonly PdfContentMarkerLayout[]
}

/** Only projects the native writer's geometry; never measures or wraps text in the browser. */
export function pdfInlineCanvasGeometry(layout: PdfContentRecordLayout | undefined, width: number, height: number,
  direction: string): PdfInlineCanvasGeometry | undefined {
  if (!layout?.textRuns || layout.textRuns.some(run => !run.glyphs) || width <= 0 || height <= 0) return undefined
  const [left, top, right, bottom] = layout.editorBounds ?? layout.bounds
  const sx = width / (right - left), sy = height / (bottom - top)
  const segment = (value: Segment): Segment => [(value[0] - left) * sx, (value[1] - top) * sy, (value[2] - left) * sx, (value[3] - top) * sy]
  const glyphs: Glyph[] = [], carets: PdfInlineCaret[] = []
  for (const run of layout.textRuns) for (const glyph of run.glyphs ?? []) {
    const bounds = segment(glyph.bounds)
    glyphs.push({ start: glyph.start, end: glyph.end, line: glyph.line, text: glyph.displayText,
      origin: [(glyph.origin[0] - left) * sx, (glyph.origin[1] - top) * sy],
      width: direction === 'vertical' ? (glyph.leading[0] + glyph.leading[2] - glyph.origin[0] * 2) * sx : Math.abs(glyph.trailing[0] - glyph.leading[0]) * sx,
      bounds: { x: bounds[0], y: bounds[1], width: bounds[2] - bounds[0], height: bounds[3] - bounds[1] }, run })
    carets.push({ offset: glyph.start, line: glyph.line, affinity: 'leading', bounds: segment(glyph.leading) },
      { offset: glyph.end, line: glyph.line, affinity: 'trailing', bounds: segment(glyph.trailing) })
  }
  for (const caret of layout.textCarets ?? []) carets.push({ ...caret, affinity: 'leading', bounds: segment(caret.bounds) })
  const vertical = direction === 'vertical', lines = new Map<number, PdfInlineCaret[]>()
  for (const caret of carets) {
    let line = lines.get(caret.line)
    if (!line) { line = []; lines.set(caret.line, line) }
    line.push(caret)
  }
  for (const line of lines.values()) line.sort((a, b) => caretAxis(a, vertical) - caretAxis(b, vertical)
    || a.offset - b.offset || (a.affinity === b.affinity ? 0 : a.affinity === 'leading' ? -1 : 1))
  const point = (value: readonly [number, number]): readonly [number, number] => [(value[0] - left) * sx, (value[1] - top) * sy]
  const markers = (layout.markers ?? []).map(marker => marker.kind === 'text'
    ? { ...marker, origin: point(marker.origin) } : { ...marker, points: marker.points.map(point) })
  return { width, height, vertical, rtl: direction === 'rtl', glyphs, carets, lines, markers }
}

function caretAxis(caret: PdfInlineCaret, vertical: boolean): number { return caret.bounds[vertical ? 1 : 0] }
function segmentDistance(bounds: Segment, x: number, y: number): number {
  const dx = Math.max(0, Math.min(bounds[0], bounds[2]) - x, x - Math.max(bounds[0], bounds[2]))
  const dy = Math.max(0, Math.min(bounds[1], bounds[3]) - y, y - Math.max(bounds[1], bounds[3]))
  return dx * dx + dy * dy
}

/** Hit testing follows the native visible lines and supports zero-width vertical caret segments. */
export function hitPdfInlineCanvas(geometry: PdfInlineCanvasGeometry, x: number, y: number): PdfInlineCaret | undefined {
  let best: PdfInlineCaret | undefined, distance = Infinity, bandDistance = Infinity
  for (const line of geometry.lines.values()) {
    let minimum = Infinity, maximum = -Infinity
    for (const caret of line) {
      minimum = Math.min(minimum, caret.bounds[geometry.vertical ? 0 : 1], caret.bounds[geometry.vertical ? 2 : 3])
      maximum = Math.max(maximum, caret.bounds[geometry.vertical ? 0 : 1], caret.bounds[geometry.vertical ? 2 : 3])
    }
    const coordinate = geometry.vertical ? x : y, band = Math.max(0, minimum - coordinate, coordinate - maximum)
    if (band > bandDistance) continue
    if (band < bandDistance) { best = undefined; distance = Infinity; bandDistance = band }
    for (const caret of line) {
      const next = segmentDistance(caret.bounds, x, y)
      if (next < distance || next === distance && caret.affinity === 'leading') { best = caret; distance = next }
    }
  }
  return best
}

export function pdfInlineCanvasCaret(geometry: PdfInlineCanvasGeometry, offset: number, previous?: PdfInlineCaret): PdfInlineCaret | undefined {
  let fallback: PdfInlineCaret | undefined
  for (const caret of geometry.carets) if (caret.offset === offset) {
    if (previous && caret.line === previous.line && caret.affinity === previous.affinity) return caret
    if (!fallback || caret.affinity === 'leading') fallback = caret
  }
  return fallback
}

/** Native line IDs drive vertical navigation; preferred position survives changes in font size. */
export function movePdfInlineCanvasCaret(geometry: PdfInlineCanvasGeometry, caret: PdfInlineCaret, key: string,
  preferred?: number): { caret: PdfInlineCaret; preferred?: number } | undefined {
  const line = geometry.lines.get(caret.line)
  if (!line?.length) return undefined
  const axis = caretAxis(caret, geometry.vertical)
  if (key === 'Home' || key === 'End') {
    const end = (key === 'End') !== geometry.rtl
    return { caret: line[end ? line.length - 1 : 0]! }
  }
  const inline = geometry.vertical ? key === 'ArrowUp' || key === 'ArrowDown' : key === 'ArrowLeft' || key === 'ArrowRight'
  if (inline) {
    const forward = key === 'ArrowRight' || key === 'ArrowDown'
    let candidate: PdfInlineCaret | undefined
    for (const stop of line) {
      const value = caretAxis(stop, geometry.vertical)
      if (forward ? value > axis + .001 : value < axis - .001) {
        if (!candidate || (forward ? value < caretAxis(candidate, geometry.vertical) : value > caretAxis(candidate, geometry.vertical))) candidate = stop
      }
    }
    if (candidate) return { caret: candidate }
    const delta = forward !== geometry.rtl ? 1 : -1
    const next = geometry.lines.get(caret.line + delta)
    return next?.length ? { caret: next[forward ? 0 : next.length - 1]! } : { caret }
  }
  const delta = geometry.vertical ? key === 'ArrowLeft' ? 1 : -1 : key === 'ArrowDown' ? 1 : -1
  const next = geometry.lines.get(caret.line + delta)
  if (!next?.length) return { caret, preferred: preferred ?? axis }
  const target = preferred ?? axis
  let best = next[0]!
  for (const stop of next) if (Math.abs(caretAxis(stop, geometry.vertical) - target) < Math.abs(caretAxis(best, geometry.vertical) - target)) best = stop
  return { caret: best, preferred: target }
}

export function pdfInlineCanvasScene(geometry: PdfInlineCanvasGeometry, scale: number,
  selection: { start: number; end: number; caret?: PdfInlineCaret; visible: boolean },
  colors: { background: string; selection: string; caret: string }): RenderScene {
  const commands: DrawCommand[] = [], clip: RenderRect = { x: 0, y: 0, width: geometry.width, height: geometry.height }
  // All backing rectangles precede text; a later glyph's background cannot cover an earlier glyph.
  for (const glyph of geometry.glyphs) {
    if (glyph.run.textBackgroundColor) commands.push({ kind: 'rect', ...glyph.bounds, fill: annotationHex(glyph.run.textBackgroundColor), clip })
    if (glyph.start < selection.end && glyph.end > selection.start) commands.push({ kind: 'rect', ...glyph.bounds, fill: colors.selection, clip })
  }
  for (const marker of geometry.markers) {
    if (marker.kind === 'text') {
      // Collapsed source text state keeps its native caret geometry. Emitting
      // a singular drawing matrix would make WebGPU's text tile projection fail.
      if ((marker.horizontalScale ?? 100) / 100 === 0) continue
      commands.push({ kind: 'text', x: marker.origin[0], y: marker.origin[1], text: marker.text,
      font: `${marker.italic ? 'italic ' : ''}${marker.bold ? '700' : '400'} ${marker.fontSize * scale}px ${JSON.stringify(marker.fontName)}`,
      color: annotationHex(marker.color), direction: 'ltr', align: 'left', baseline: 'alphabetic', clip,
      ...(marker.horizontalScale === undefined || marker.horizontalScale === 100 ? {} : {
        matrix: { a: marker.horizontalScale / 100, b: 0, c: 0, d: 1, e: marker.origin[0] * (1 - marker.horizontalScale / 100), f: 0 },
      }) })
    }
    else {
      const points = marker.points.map(([x, y]) => ({ x, y }))
      if (marker.fill) commands.push({ kind: 'polygon', points, fill: annotationHex(marker.fill), clip })
      if (marker.stroke) for (let index = 0; index < points.length - (marker.closed ? 0 : 1); index++) {
        const start = points[index]!, end = points[(index + 1) % points.length]!
        commands.push({ kind: 'line', x1: start.x, y1: start.y, x2: end.x, y2: end.y,
          color: annotationHex(marker.stroke), width: marker.lineWidth * scale, clip })
      }
    }
  }
  for (const glyph of geometry.glyphs) {
    if ((glyph.run.horizontalScale ?? 100) / 100 === 0) continue
    const size = glyph.run.fontSize * scale, [x, y] = glyph.origin
    const color = annotationHex(glyph.run.textColor)
    const family = JSON.stringify(glyph.run.fontName)
    commands.push({ kind: 'text', x, y, text: glyph.text,
      font: `${glyph.run.italic ? 'italic ' : ''}${glyph.run.bold ? '700' : '400'} ${size}px ${family}`,
      color, direction: 'ltr', align: 'left', baseline: 'alphabetic', clip,
      ...(glyph.run.horizontalScale === undefined || glyph.run.horizontalScale === 100 ? {} : {
        matrix: { a: glyph.run.horizontalScale / 100, b: 0, c: 0, d: 1, e: x * (1 - glyph.run.horizontalScale / 100), f: 0 },
      }) })
    for (const [enabled, offset] of [[glyph.run.underline, -.13], [glyph.run.strikeout, .29]] as const) if (enabled) {
      const line = geometry.vertical ? { x1: glyph.bounds.x + glyph.bounds.width - size * offset, y1: y, x2: glyph.bounds.x + glyph.bounds.width - size * offset, y2: y - size }
        : { x1: glyph.bounds.x, y1: y - size * offset, x2: glyph.bounds.x + glyph.bounds.width, y2: y - size * offset }
      commands.push({ kind: 'line', ...line, width: size * .055, color, clip })
    }
  }
  if (selection.visible && selection.start === selection.end && selection.caret) {
    const [x1, y1, x2, y2] = selection.caret.bounds
    commands.push({ kind: 'line', x1, y1, x2, y2, color: colors.caret, width: 1, clip })
  }
  return { width: geometry.width, height: geometry.height, background: colors.background, commands }
}

/** Other records share the same returned layout, so edited line breaks and list
 * counters update together without measuring or renumbering in JavaScript. */
export function pdfInlineContentScene(records: readonly PdfContentRecordLayout[], activeId: string | undefined,
  width: number, height: number, direction: string, scale: number): RenderScene {
  const backgrounds: DrawCommand[] = [], foregrounds: DrawCommand[] = []
  for (const record of records) {
    if (record.id === activeId) continue
    const geometry = pdfInlineCanvasGeometry({ ...record, bounds: [0, 0, 1, 1], editorBounds: undefined }, width, height, direction)
    if (!geometry) continue
    const [left, top, right, bottom] = record.editorBounds ?? record.bounds
    const clip = { x: left * width, y: top * height, width: (right - left) * width, height: (bottom - top) * height }
    const scene = pdfInlineCanvasScene(geometry, scale, { start: 0, end: 0, visible: false },
      { background: 'transparent', selection: 'transparent', caret: 'transparent' })
    for (const command of scene.commands) (command.kind === 'rect' ? backgrounds : foregrounds).push({ ...command, clip })
  }
  return { width, height, background: 'transparent', commands: [...backgrounds, ...foregrounds] }
}

/** Inverse CSS rotation around the editor's center; its bounding rect is not its local frame. */
export function pdfInlineLocalPoint(x: number, y: number, centerX: number, centerY: number, width: number, height: number, angle: number, flipX = false, flipY = false) {
  const radians = -angle * Math.PI / 180, dx = x - centerX, dy = y - centerY
  return { x: (dx * Math.cos(radians) - dy * Math.sin(radians)) * (flipX ? -1 : 1) + width / 2,
    y: (dx * Math.sin(radians) + dy * Math.cos(radians)) * (flipY ? -1 : 1) + height / 2 }
}

export function pdfInlineWord(text: string, offset: number): { start: number; end: number } {
  if (typeof Intl.Segmenter === 'function') for (const item of new Intl.Segmenter(undefined, { granularity: 'word' }).segment(text)) {
    if (item.index <= offset && item.index + item.segment.length > offset) return { start: item.index, end: item.index + item.segment.length }
  }
  let start = Math.min(text.length, Math.max(0, offset))
  if (start > 0 && /[\uDC00-\uDFFF]/u.test(text[start] ?? '')) start--
  return { start, end: Math.min(text.length, start + ((text.codePointAt(start) ?? 0) > 0xffff ? 2 : 1)) }
}
