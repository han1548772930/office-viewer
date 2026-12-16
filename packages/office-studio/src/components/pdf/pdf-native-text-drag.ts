import type { PdfContentObject, PdfContentObjectTransformPreview } from '../../api/pdf-facade.ts'
import type { PdfContentRecordLayout } from '../../features/pdf/pdf-native-client.ts'
import type { PdfPage } from '../../features/pdf/pdf-page-plan.ts'
import { createCanvas2DDriver } from '../../rendering/canvas2d.ts'
import type { ImageCommand } from '../../rendering/contracts.ts'
import { pdfInlineContentScene } from './pdf-inline-canvas.ts'
import { pdfInlinePlacement } from './pdf-inline-record.ts'

/** Left-aligned, unwrapped source text keeps its glyph positions during resize. */
export function canProjectNativeText(object: PdfContentObject): boolean {
  return !!object.nativeMetrics && object.kind === 'text' && !object.wordArt && !object.body && !object.wrap
    && object.direction === 'ltr' && object.alignment === 'left' && !object.fill && !object.stroke
    && !object.flipX && !object.flipY && !object.text.includes('\n') && !object.text.includes('\r')
    && (!object.autoFit || object.autoFit === 'none')
}

export function nativeTextTile(document: Document, page: PdfPage, object: PdfContentObject,
  records: readonly PdfContentRecordLayout[], width: number, height: number) {
  const frame = pdfInlinePlacement(object, [0, 0, 1, 1], width, height, page.rotation)
  if (frame.width > 3072 || frame.height > 3072 || frame.width * frame.height > 3_000_000) return
  const scale = width / (page.rotation % 180 ? page.height : page.width)
  const scene = pdfInlineContentScene(records, undefined, frame.width, frame.height, object.direction, scale)
  if (!scene.commands.some(command => command.kind === 'text')) return
  const tile = document.createElement('canvas')
  const driver = createCanvas2DDriver(tile)
  try {
    driver.resize(frame.width, frame.height, 1)
    driver.render(scene)
  } catch (reason) { driver.dispose(); throw reason }
  return {
    dispose() { driver.dispose() },
    project(transform: PdfContentObjectTransformPreview): ImageCommand {
      const next = pdfInlinePlacement({ ...object, ...transform }, [0, 0, 1, 1], width, height, page.rotation)
      // Clip at the new right/bottom edge, without stretching the glyphs.
      return { kind: 'image', source: tile, x: next.left, y: next.top, width: next.width, height: next.height,
        rotation: next.angle, sourceRect: { x: 0, y: 0, width: next.width / frame.width, height: next.height / frame.height } }
    },
  }
}
