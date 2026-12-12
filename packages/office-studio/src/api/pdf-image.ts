import type { PdfAnnotationBounds } from '../features/pdf/pdf-annotation-model.ts'
import type { PdfContentImage, PdfContentObject } from '../features/pdf/pdf-content-object-model.ts'
import type { NativePdfTaskOptions } from '../features/pdf/pdf-native-client.ts'
import type { FPdfPage } from './pdf-facade.ts'
import { FPdfEditableElement } from './pdf-structured-content.ts'

export type PdfImageContentObject = PdfContentObject & { readonly kind: 'image'; readonly image: PdfContentImage }

export class FPdfImage extends FPdfEditableElement<PdfImageContentObject> {
  constructor(private readonly imagePage: FPdfPage, id: string) { super(imagePage, id) }

  getType(): 'image' { return 'image' }

  getData(): Readonly<PdfImageContentObject> {
    const object = this.page.getContentObjects().find(candidate => candidate.id === this.getId())
    if (object?.kind !== 'image' || !object.image) throw new Error('PDF image no longer exists.')
    return object as PdfImageContentObject
  }

  getAssetId(): string { return this.getData().image.assetId }
  getOpacity(): number { return this.getData().image.opacity ?? 1 }

  setOpacity(opacity: number): this {
    if (!Number.isFinite(opacity) || opacity < 0 || opacity > 1) throw new RangeError('Invalid PDF image opacity.')
    const current = this.getData()
    if ((current.image.opacity ?? 1) === opacity) return this
    return this.change({ image: { ...current.image, opacity } }, current)
  }

  /** Crop edges in normalized oriented-image coordinates. Null denotes the whole image. */
  getCrop(): PdfAnnotationBounds | null {
    const crop = this.getData().image.crop
    return crop[0] === 0 && crop[1] === 0 && crop[2] === 1 && crop[3] === 1 ? null : crop
  }

  setCrop(crop: PdfAnnotationBounds | null): this {
    const current = this.getData()
    return this.change({ image: { ...current.image, crop: crop ?? [0, 0, 1, 1] } }, current)
  }

  async replaceSource(source: Blob, options?: NativePdfTaskOptions): Promise<this> {
    this.getData()
    if (!await this.imagePage.replaceImage(this.getId(), source, options)) throw new Error('PDF image replacement was not accepted.')
    return this
  }
}
