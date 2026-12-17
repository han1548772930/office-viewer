import { DocDrawingKind, DocWrapStyle } from '../../../domain/document-kinds'
import type { DocumentBlock } from '../../../domain/model'
import { documentImageAtom } from '../images/document-image-atom'
import { documentChartGlyph } from './document-chart-layout'
import { documentImageGroupBox, documentImageObstacle, positionDocumentImage, type DocumentImageObstacle } from './document-image-layout'
import { documentShapeGlyph, positionDocumentFloatingShape, type DocumentFloatingShape } from './document-shape-layout'
import type { DocumentTextLayoutDisplay, LayoutColumn, LayoutFlowLocation, LayoutImage, LayoutPage } from './document-layout-types'

export interface DocumentParagraphFloatingPlacement {
  images: Array<{ image: LayoutImage; obstacle?: DocumentImageObstacle; grouped: boolean }>
  shapes: DocumentFloatingShape[]
}

/** Pure anchor geometry shared by actual placement and pagination probes.
 * Probing never publishes an image or registers a live flow obstacle. */
export function documentParagraphFloatingPlacement(block: DocumentBlock, page: LayoutPage, column: LayoutColumn,
  location: LayoutFlowLocation, paragraphY: number, maximumHeight: number, display?: DocumentTextLayoutDisplay): DocumentParagraphFloatingPlacement {
  const images: DocumentParagraphFloatingPlacement['images'] = [], shapes: DocumentFloatingShape[] = []
  let sourceOffset = 0
  for (const run of block.runs) {
    const chart = documentChartGlyph(run, display, column.width, maximumHeight)
    if (chart && chart.chart.placement.wrappingStyle !== DocWrapStyle.Inline
      && (!chart.group || chart.group.primaryRef.kind === DocDrawingKind.Chart && chart.group.primaryId === chart.chartId)) {
      const rectangle = { ...positionDocumentImage(chart.chart.placement, page, column, paragraphY, chart.box),
        width: chart.box.width, height: chart.box.height }, obstacle = documentImageObstacle(rectangle, chart.chart.placement)
      shapes.push({ shapeId: 'chart:' + chart.chartId, rectangle, pageX: page.x, paragraphY, ...(obstacle ? { obstacle } : {}) })
    }
    const shape = documentShapeGlyph(run, display, column.width, maximumHeight)
    if (shape && (shape.group?.placement ?? shape.shape.placement).wrappingStyle !== DocWrapStyle.Inline
      && (!shape.group || shape.group.primaryRef.kind === DocDrawingKind.Shape && shape.group.primaryId === shape.shapeId)) {
      shapes.push(positionDocumentFloatingShape(shape, page, column, paragraphY))
    }
    const atom = documentImageAtom(run), group = atom && display?.drawingGroups?.get('image:' + atom.imageId)
    if (atom && (group?.placement.wrappingStyle ?? atom.image.wrappingStyle ?? 'inline') !== 'inline'
      && (!group || group.primaryRef.kind === DocDrawingKind.Image && group.primaryId === atom.imageId)) {
      const image = group ? { ...atom.image, ...group.placement } : atom.image, box = documentImageGroupBox(image, column.width, maximumHeight, group)
      const positioned: LayoutImage = { ...positionDocumentImage(image, page, column, paragraphY, box), ...box,
        blockId: atom.imageId, src: image.src, alt: image.alt, page: page.index, ...location, objectImage: true,
        angle: image.angle, flipX: image.flipX, flipY: image.flipY, crop: image.crop, wrappingStyle: image.wrappingStyle, layer: image.layer ?? 0,
        anchor: { target: { blockId: block.id }, startOffset: sourceOffset, endOffset: sourceOffset + run.text.length } }
      const obstacle = documentImageObstacle(positioned, image)
      images.push({ image: positioned, obstacle, grouped: !!group })
      if (group) shapes.push({ shapeId: 'image:' + atom.imageId, rectangle: positioned, pageX: page.x, paragraphY })
    }
    sourceOffset += run.text.length
  }
  return { images, shapes }
}

export function documentParagraphFloatingObstacles(placement: DocumentParagraphFloatingPlacement): DocumentImageObstacle[] {
  return [...placement.images, ...placement.shapes].flatMap(item => item.obstacle ? [item.obstacle] : [])
}
