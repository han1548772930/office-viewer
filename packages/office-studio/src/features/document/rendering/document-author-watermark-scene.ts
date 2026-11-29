import type { DrawCommand } from '../../../rendering/contracts'
import type { LayoutPage } from '../layout/document-layout-types'
import type { DocumentWatermarkRule } from '../../../domain/document-watermark'
import type { DocumentPageWatermarkSources } from '../watermark/document-watermark-page-cache'

export function appendDocumentPageWatermarks(commands: DrawCommand[], page: LayoutPage, rectangle: { x: number; y: number; width: number; height: number },
  sources: DocumentPageWatermarkSources | undefined, layer: DocumentWatermarkRule['layer']): void {
  for (const image of sources?.get(page.index) ?? []) if (image.layer === layer) commands.push({ kind: 'image', ...rectangle,
    source: image.source, sourceVersion: image.sourceVersion, clip: { ...rectangle } })
}
