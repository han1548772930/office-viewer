import { prepareSheetImageFiles } from '../../sheet-images/sheet-image-io'
import { blocksFromHtml, createParagraph, type DocumentImage } from '../model/document-model'
import type { DocumentClipboardData } from './document-clipboard'

export async function prepareDocumentClipboardMedia(data: DocumentClipboardData, signal: AbortSignal, current: () => boolean): Promise<DocumentClipboardData> {
  const { files, ...payload } = data
  // Clipboard MIME entries are alternative representations of one selection.
  // Rich HTML already containing that selection must not gain a second raster copy.
  if (!files?.length || payload.text && !payload.html || payload.html && blocksFromHtml(payload.html).length) return payload
  const resources = await prepareSheetImageFiles(files, { signal, current })
  const imageBlocks = resources.map(resource => {
    const block = createParagraph()
    block.type = 'image'
    block.runs = []
    block.metadata.image = { src: resource.source, alt: resource.name, width: resource.width, height: resource.height,
      wrappingStyle: 'inline', keepAspectRatio: true, resourceId: resource.id, intrinsicWidth: resource.width, intrinsicHeight: resource.height,
      mimeType: resource.mimeType, byteLength: resource.byteLength } satisfies DocumentImage
    return block
  })
  return { ...payload, imageBlocks }
}
