import { PdfObjectKind } from '../features/pdf/pdf-kinds.ts'
import type { PdfAnnotationBounds } from '../features/pdf/pdf-annotation-model.ts'
import { contentObjectId, MAX_PDF_IMAGE_BYTES, type PdfContentImage, type PdfContentObject } from '../features/pdf/pdf-content-object-model.ts'
import { pdfImageSourceType, type PdfImageSourceOptions, type PdfImageSourceType } from '../features/pdf/pdf-image-source.ts'
import type { NativePdfTaskOptions } from '../features/pdf/pdf-native-client.ts'
import { pdfImageCropFractions, type PdfImageCropPoints } from '../features/pdf/pdf-image-insertion.ts'
import type { FPdfPage } from './pdf-facade.ts'
import { FPdfEditableElement, type PdfElementTransformInput } from './pdf-structured-content.ts'

export type PdfImageContentObject = PdfContentObject & { readonly kind: 'image'; readonly image: PdfContentImage }

export class FPdfImage extends FPdfEditableElement<PdfImageContentObject> {
  private readonly imagePage: FPdfPage
  constructor(imagePage: FPdfPage, id: string) { super(imagePage, id); this.imagePage = imagePage }

  getType(): 'image' { return 'image' }

  getData(): Readonly<PdfImageContentObject> {
    const object = this.page.getContentObjects().find(candidate => candidate.id === this.getId())
    if (object?.kind !== PdfObjectKind.IMAGE || !object.image) throw new Error('PDF image no longer exists.')
    return object as PdfImageContentObject
  }

  /** Untyped Blob inputs and native images without source metadata have no known provenance. */
  getImageSourceType(): PdfImageSourceType | undefined { return this.getData().image.imageSourceType }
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

  getCropPoints(): PdfImageCropPoints | null {
    const crop = this.getCrop()
    if (!crop) return null
    const { width, height } = this.getTransform()
    return Object.freeze({ left: width * crop[0], top: height * crop[1], right: width * crop[2], bottom: height * crop[3] })
  }

  setCrop(crop: PdfAnnotationBounds | PdfImageCropPoints | null): this {
    const current = this.getData(), { width, height } = this.getTransform()
    return this.change({ image: { ...current.image, crop: crop === null ? [0, 0, 1, 1] : pdfImageCropFractions(crop, width, height) } }, current)
  }

  /** Resize the frame with the visible region, preserving the image scale and page position. */
  cropFrame(crop: PdfAnnotationBounds | null): this {
    if (!this.imagePage.cropImage(this.getId(), this.getAssetId(), crop)) throw new Error('PDF image crop was not accepted.')
    return this
  }

  /** Extract the original image under the current document copy policy. Native objects require a Worker read. */
  async getSource(options: NativePdfTaskOptions = {}): Promise<Blob> {
    const asset = this.getAssetId(), revision = this.imagePage.getRevision()
    options.signal?.throwIfAborted()
    const data = await this.imagePage.copyContentObject(this.getId(), options)
    options.signal?.throwIfAborted()
    if (!this.imagePage.can('copy') || this.imagePage.getRevision() !== revision || !data?.image || data.object.image?.assetId !== asset || this.getAssetId() !== asset) {
      throw new Error('PDF image source is unavailable or has changed.')
    }
    return data.image
  }

  /** Capture a detached builder only if the same image is still current after extraction. */
  async toBuilder(options?: NativePdfTaskOptions): Promise<FPdfImageBuilder> {
    const revision = this.imagePage.getRevision(), before = this.getData(), transform = this.getTransform(), crop = this.getCropPoints()
    const source = await this.getSource(options)
    options?.signal?.throwIfAborted()
    if (!this.imagePage.can('copy') || this.imagePage.getRevision() !== revision || JSON.stringify(before) !== JSON.stringify(this.getData())) throw new Error('PDF image changed while creating its builder.')
    const builder = this.imagePage.newImage(this.getId()).setSource(source, before.image.imageSourceType)
      .setAbsolutePosition(transform.left, transform.top).setSize(transform.width, transform.height).setRotation(transform.rotation).setFlip(transform.flipX, transform.flipY)
    if (crop) builder.setCrop(crop)
    if (before.image.opacity !== undefined) builder.setOpacity(before.image.opacity)
    return builder
  }

  setSource(source: Blob | string, options?: PdfImageSourceOptions): Promise<this>
  setSource(source: Blob | string, imageSourceType: PdfImageSourceType, options?: NativePdfTaskOptions): Promise<this>
  setSource(source: Blob | string, typeOrOptions?: PdfImageSourceType | PdfImageSourceOptions, options?: NativePdfTaskOptions): Promise<this> {
    return this.replaceSource(source, typeof typeOrOptions === 'string' ? { ...options, imageSourceType: typeOrOptions } : typeOrOptions)
  }

  async replaceSource(source: Blob | string, options?: PdfImageSourceOptions): Promise<this> {
    this.getData()
    if (!await this.imagePage.replaceImage(this.getId(), source, options)) throw new Error('PDF image replacement was not accepted.')
    return this
  }
}

export interface PdfImageBuilderInfo {
  readonly unitId: string
  readonly pageId: string
  readonly element: {
    readonly id: string
    readonly source: Blob | string
    readonly imageSourceType?: PdfImageSourceType
    readonly transform: PdfElementTransformInput
    readonly crop?: PdfImageCropPoints
    readonly opacity?: number
  }
}

/** A detached placement. The original Blob is immutable and remains available for Worker inspection. */
export class FPdfImageBuilder {
  private source?: Blob | string
  private imageSourceType?: PdfImageSourceType
  private transform = { left: 0, top: 0, width: 288, height: 162, rotation: 0, flipX: false, flipY: false }
  private crop?: PdfImageCropPoints
  private opacity?: number

  private readonly unitId: string
  private readonly pageId: string
  private readonly id: string
  constructor(unitId: string, pageId: string, id: string) {
    this.unitId = unitId
    this.pageId = pageId
    this.id = id
    if (!contentObjectId(id)) throw new TypeError('Invalid PDF image ID.')
  }

  setSource(source: Blob | string, imageSourceType?: PdfImageSourceType): this {
    if (typeof source === 'string' ? !source.trim() : !(source instanceof Blob) || !source.size || source.size > MAX_PDF_IMAGE_BYTES) {
      throw new TypeError('Invalid PDF image source.')
    }
    this.imageSourceType = pdfImageSourceType(source, imageSourceType)
    this.source = source
    return this
  }

  setAbsolutePosition(left: number, top: number): this {
    if (!Number.isFinite(left) || !Number.isFinite(top)) throw new RangeError('Invalid PDF image position.')
    Object.assign(this.transform, { left, top })
    return this
  }

  setSize(width: number, height: number): this {
    if (!Number.isFinite(width) || !Number.isFinite(height) || width <= 0 || height <= 0) throw new RangeError('Invalid PDF image size.')
    Object.assign(this.transform, { width, height })
    return this
  }

  setRotation(rotation: number): this {
    if (!Number.isFinite(rotation)) throw new RangeError('Invalid PDF image rotation.')
    this.transform.rotation = rotation
    return this
  }

  setFlip(flipX: boolean, flipY: boolean): this {
    if (typeof flipX !== 'boolean' || typeof flipY !== 'boolean') throw new TypeError('Invalid PDF image reflection.')
    Object.assign(this.transform, { flipX, flipY })
    return this
  }

  setCrop(crop: PdfImageCropPoints): this {
    if (![crop?.left, crop?.top, crop?.right, crop?.bottom].every(Number.isFinite) || crop.right <= crop.left || crop.bottom <= crop.top) {
      throw new RangeError('Invalid PDF image crop.')
    }
    this.crop = { ...crop }
    return this
  }

  setOpacity(opacity: number): this {
    if (!Number.isFinite(opacity) || opacity < 0 || opacity > 1) throw new RangeError('Invalid PDF image opacity.')
    this.opacity = opacity
    return this
  }

  build(): PdfImageBuilderInfo {
    if (!this.source) throw new TypeError('PDF image source is required.')
    if (this.crop) pdfImageCropFractions(this.crop, this.transform.width, this.transform.height)
    return { unitId: this.unitId, pageId: this.pageId, element: { id: this.id, source: this.source,
      ...(this.imageSourceType && { imageSourceType: this.imageSourceType }),
      transform: { ...this.transform }, ...(this.crop && { crop: { ...this.crop } }), opacity: this.opacity } }
  }
}
