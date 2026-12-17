import { PdfObjectKind } from '../features/pdf/pdf-kinds.ts'
import type { FPdfPage } from './pdf-facade.ts'
import { FPdfTransformable, pdfElementPageSize, projectedPdfElementBounds, type PdfPageElementPlacement } from './pdf-structured-content.ts'
import { normalizeContentObject, type PdfContentObject, type PdfContentObjectInput } from '../features/pdf/pdf-content-object-model.ts'
import { pdfStructuredRgb, type PdfTextFill } from '../features/pdf/pdf-structured-content.ts'
import { normalizePdfWordArt, type PdfWordArtGradient, type PdfWordArtPreset, type PdfWordArtStyle } from '../features/pdf/pdf-word-art.ts'

export interface PdfWordArtInsertOptions extends PdfPageElementPlacement {
  readonly text: string
  readonly preset?: PdfWordArtPreset
  readonly style?: Partial<PdfWordArtStyle>
  readonly fontFamily?: string
  readonly fontSize?: number
  readonly bold?: boolean
  readonly italic?: boolean
  readonly fill?: PdfTextFill
}

type WordArtPage = Pick<FPdfPage, 'getGeometry' | 'getContentObjects' | 'addContentObject' | 'updateContentObject' | 'removeContentObject'> & Partial<Pick<FPdfPage, 'moveContentObject'>>

/** Editable glyph text and appearance owned by a native PDF page. */
export class FPdfWordArt extends FPdfTransformable<WordArtPage> {
  getType(): 'wordArt' { return 'wordArt' }
  protected currentObject() { return this.getData() }

  getData(): Readonly<PdfContentObject & { wordArt: PdfWordArtStyle }> {
    const object = this.page.getContentObjects().find(object => object.id === this.id && object.kind === PdfObjectKind.TEXT && object.wordArt)
    if (!object?.wordArt) throw new Error('PDF WordArt no longer exists.')
    const normalized = normalizeContentObject(object)
    return Object.freeze({ ...normalized, id: object.id, basisRotation: object.basisRotation, wordArt: normalized.wordArt! })
  }
  getStyle(): PdfWordArtStyle { return this.getData().wordArt }
  getText(): string { return this.getData().text }
  setText(text: string): this { return this.change({ text }) }
  setStyle(style: Partial<PdfWordArtStyle>): this { return this.change({ wordArt: normalizePdfWordArt({ ...this.getStyle(), ...style }) }) }
  setFill(color: PdfTextFill, gradient: PdfWordArtGradient | null = null): this {
    return this.change({ textColor: pdfStructuredRgb(color), wordArt: { ...this.getStyle(), gradient } })
  }
  remove(): void {
    this.getData()
    if (!this.page.removeContentObject(this.id)) throw new Error('PDF WordArt removal was not accepted.')
  }

  private change(patch: Partial<PdfContentObjectInput>): this {
    const current = normalizeContentObject(this.getData())
    const next = normalizeContentObject({ ...current, ...patch })
    if (JSON.stringify(current) !== JSON.stringify(next) && !this.page.updateContentObject(this.id, patch)) {
      throw new Error('PDF WordArt update was not accepted.')
    }
    return this
  }
}

export function insertPdfWordArt(page: WordArtPage, options: PdfWordArtInsertOptions): FPdfWordArt {
  const [width, height] = pdfElementPageSize(page)
  const artworkWidth = options.width ?? Math.min(300, width * .75)
  const artworkHeight = options.height ?? Math.min(120, height * .3)
  const left = options.left ?? (width - artworkWidth) / 2
  const top = options.top ?? (height - artworkHeight) / 2
  const bounds = projectedPdfElementBounds(page, { ...options, width: artworkWidth, height: artworkHeight, left, top }, artworkHeight)
  const wordArt = normalizePdfWordArt({ ...options.style, preset: options.preset ?? options.style?.preset })
  const id = page.addContentObject({
    kind: 'text', bounds, wordArt, angle: options.rotation, text: options.text,
    textColor: pdfStructuredRgb(options.fill ?? '#29529a'), fontName: options.fontFamily, fontSize: options.fontSize ?? 34,
    bold: options.bold ?? true, italic: options.italic, alignment: 'center', wrap: true,
  }, { id: options.id, index: options.index })
  if (!id) throw new Error('PDF WordArt insertion was not accepted.')
  return new FPdfWordArt(page, id)
}

export function getPdfWordArts(page: WordArtPage): readonly FPdfWordArt[] {
  return page.getContentObjects().filter(object => object.kind === PdfObjectKind.TEXT && object.wordArt).map(object => new FPdfWordArt(page, object.id))
}
