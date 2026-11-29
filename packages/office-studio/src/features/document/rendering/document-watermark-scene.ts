import type { RenderScene } from '../../../rendering/contracts'

export interface DocumentWatermarkSceneOptions {
  watermarkImageSource?: CanvasImageSource
  watermarkImageVersion?: number
}

/** The instance watermark is fixed to the viewport, above content and editor
 * decorations. Its cached transparent raster already owns alpha/rotation. */
export function appendDocumentWatermarkScene(scene: RenderScene, options: DocumentWatermarkSceneOptions): void {
  if (!options.watermarkImageSource || scene.width <= 0 || scene.height <= 0) return
  scene.commands.push({ kind: 'image', x: 0, y: 0, width: scene.width, height: scene.height,
    source: options.watermarkImageSource, sourceVersion: options.watermarkImageVersion })
}
