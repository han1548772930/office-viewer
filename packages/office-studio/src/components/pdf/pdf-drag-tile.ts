import { PdfObjectKind } from '../../features/pdf/pdf-kinds.ts'
import type { PdfAnnotation, PdfContentObject, PdfLinkTransformPreview, PdfContentObjectTransformPreview, PdfAnnotationTransformPreview, PdfRectangle } from '../../api/pdf-facade.ts'
import type { PdfRenderedPage } from '../../features/pdf/pdf-native-client.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import type { ImageCommand } from '../../rendering/contracts.ts'
import { pdfInlinePlacement } from './pdf-inline-record.ts'

export type Transform = PdfContentObjectTransformPreview | PdfAnnotationTransformPreview | PdfLinkTransformPreview
export interface DragTile {
  dispose(): void
  project(transform: Transform): ImageCommand
}

export type DragTarget = PdfContentObject | PdfAnnotation | PdfRectangle

/** Move the original paint, including embedded glyphs and TJ spacing, without
 * asking the browser to substitute a font. The native backdrop owns the paper. */
export function translationTile(document: Document, page: PdfPage, target: DragTarget,
  source: HTMLCanvasElement, { width, height, pixels }: PdfRenderedPage): DragTile | undefined {
  if (source.width !== width || source.height !== height || pixels.length !== width * height * 4) return
  const object = 'basisRotation' in target ? target : undefined
  const bounds = 'bounds' in target ? target.bounds : [target.x, target.y, target.x + target.width, target.y + target.height] as const
  const origin = 'frame' in target && target.frame ? target.frame.bounds : bounds
  const frame = object ? pdfInlinePlacement(object, [0, 0, 1, 1], width, height, page.rotation)
    : { left: bounds[0] * width, top: bounds[1] * height, width: (bounds[2] - bounds[0]) * width, height: (bounds[3] - bounds[1]) * height, angle: 0 }
  const scale = width / (page.rotation % 180 ? page.height : page.width)
  const margin = 'lineWidth' in target ? Math.ceil(target.lineWidth * scale / 2) : 0
  const angle = frame.angle * Math.PI / 180
  const cos = Math.abs(Math.cos(angle)), sin = Math.abs(Math.sin(angle))
  const cx = frame.left + frame.width / 2, cy = frame.top + frame.height / 2
  const rx = (frame.width * cos + frame.height * sin) / 2, ry = (frame.width * sin + frame.height * cos) / 2
  const x = Math.max(0, Math.floor(cx - rx - margin)), y = Math.max(0, Math.floor(cy - ry - margin))
  const w = Math.min(width, Math.ceil(cx + rx + margin)) - x, h = Math.min(height, Math.ceil(cy + ry + margin)) - y
  if (w <= 0 || h <= 0 || w * h > 3_000_000) return
  const ink = source.getContext('2d')?.getImageData(x, y, w, h)
  if (!ink) return
  const color = object?.kind === PdfObjectKind.TEXT && !object.wordArt && !object.body && !object.fill && !object.stroke && !object.textBackgroundColor
    ? object.textColor.map(channel => Math.round(channel * 255)) : undefined
  let painted = false
  for (let row = 0; row < h; row++) {
    let offset = ((y + row) * width + x) * 4
    for (let i = row * w * 4; i < (row + 1) * w * 4; i += 4, offset += 4) {
      if (!color) {
        // Multiple colors and custom appearances have no single foreground color.
        // Preserve the actual RGB samples and leave unchanged paper transparent.
        if (ink.data[i] === pixels[offset] && ink.data[i + 1] === pixels[offset + 1] && ink.data[i + 2] === pixels[offset + 2]) ink.data[i + 3] = 0
        else painted = true
        continue
      }
      // Solve pixel = paper + coverage * (ink - paper) across all three channels.
      let projection = 0, contrast = 0
      for (let c = 0; c < 3; c++) {
        const paper = pixels[offset + c]!, delta = color[c]! - paper
        projection += (ink.data[i + c]! - paper) * delta
        contrast += delta * delta
        ink.data[i + c] = color[c]!
      }
      ink.data[i + 3] = contrast ? 255 * projection / contrast : 0
      if (ink.data[i + 3]) painted = true
    }
  }
  if (!painted && 'bounds' in target) return
  const tile = document.createElement('canvas')
  tile.width = w; tile.height = h
  const context = tile.getContext('2d')
  if (!context) return
  context.putImageData(ink, 0, 0)
  return {
    dispose() { tile.width = tile.height = 1 },
    project(transform) {
      const left = 'bounds' in transform ? transform.bounds[0] : transform.x
      const top = 'bounds' in transform ? transform.bounds[1] : transform.y
      return { kind: 'image', source: tile, x: x + Math.round((left - origin[0]) * width),
        y: y + Math.round((top - origin[1]) * height), width: w, height: h }
    },
  }
}
