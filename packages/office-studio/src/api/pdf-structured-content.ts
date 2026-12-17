import { PdfObjectKind } from '../features/pdf/pdf-kinds.ts'
import type { FPdfPage } from './pdf-facade.ts'
import type { PdfAnnotationBounds } from '../features/pdf/pdf-annotation-model.ts'
import { pdfDefaultElementInsertionPlacement, type PdfElementInsertionPreset } from '../features/pdf/pdf-content-placement.ts'
import { withPdfTextInsertionDefaults } from '../features/pdf/pdf-content-text-defaults.ts'
import { normalizeContentObject, type PdfContentObject, type PdfContentObjectInput, type PdfContentObjectInsertion } from '../features/pdf/pdf-content-object-model.ts'
import { patchPdfCellStyle } from '../features/pdf/pdf-table-formatting.ts'
import { newPdfTable, nextPdfRecordId, pdfStructuredRgb, PDF_TABLE_THEMES,
  type PdfBlockTextStyle, type PdfListContent, type PdfListItem, type PdfListItemInput, type PdfListKind, type PdfListPreset,
  type PdfParagraphBlock, type PdfParagraphBlockInput, type PdfParagraphContent, type PdfParagraphStyle,
  type PdfStructuredContent, type PdfTableCell, type PdfTableCellStyle, type PdfTableCellTextStyle, type PdfTableContent, type PdfTableRange,
  type PdfTableTheme, type PdfTextFill, type PdfTextListStyle, type PdfTextRun } from '../features/pdf/pdf-structured-content.ts'
import { formatPdfTextList, pdfTextRecordListStyle } from '../features/pdf/pdf-text-formatting.ts'
import { deletePdfListItemBoundary, deletePdfTextRecordBoundary, enterPdfListItem, enterPdfTextRecord, insertPdfRecord, movePdfListItem, movePdfRecord, pdfTextRecordRuns, removePdfListItem, setPdfListItemLevel,
  setPdfListItemParagraph, setPdfTextRecordRangeStyle, setPdfTextRecordStyle, splitPdfTextRecord, updatePdfRecord, updatePdfTextRecord,
  type PdfTextDeleteDirection, type PdfTextRecordSelection } from '../features/pdf/pdf-structured-records.ts'
import { changePdfTableAxis, mergePdfTableCells, navigatePdfTableCell, pdfTableIndex, pdfTableRangeAtCell, resizePdfTable, setPdfTableAxisSize, splitPdfTableCell } from '../features/pdf/pdf-table-structure.ts'
import { formatPdfTextBoxContent, pdfTextBoxContent, pdfTextBoxRecord, replacePdfTextBoxText } from '../features/pdf/pdf-text-box-content.ts'

export interface PdfPageElementPlacement extends PdfContentObjectInsertion {
  readonly left?: number
  readonly top?: number
  readonly width?: number
  readonly height?: number
  readonly rotation?: number
}

interface TextOptions extends PdfPageElementPlacement, PdfBlockTextStyle {
  readonly text: string
  readonly fontFamily?: string
  readonly fontSize?: number
  readonly fill?: PdfTextFill
}

export interface PdfParagraphInsertOptions extends TextOptions {
  readonly autoFit?: PdfContentObjectInput['autoFit']
  readonly autoFitMinHeight?: number
}
export interface PdfListInsertOptions extends TextOptions {
  readonly kind: PdfListKind
  readonly preset: PdfListPreset
}
export interface PdfTableInsertOptions extends PdfPageElementPlacement, PdfTableTheme, PdfBlockTextStyle {
  readonly rowCount: number
  readonly columnCount: number
  readonly cellTexts?: readonly string[]
  readonly defaultCellStyle?: PdfTableCellStyle
}

type StructuredPage = Pick<FPdfPage, 'getGeometry' | 'getContentObjects' | 'addContentObject' | 'updateContentObject' | 'moveContentObject' | 'removeContentObject'>
  & Partial<Pick<FPdfPage, 'getContentLayout' | 'getRevision'>>

export function pdfElementPageSize(page: Pick<FPdfPage, 'getGeometry'>): readonly [number, number] {
  const { width, height, rotation } = page.getGeometry()
  return rotation % 180 === 0 ? [width, height] : [height, width]
}

export function projectedPdfElementBounds(page: Pick<FPdfPage, 'getGeometry'>, options: PdfPageElementPlacement, defaultHeight: number): PdfAnnotationBounds {
  const [pageWidth, pageHeight] = pdfElementPageSize(page)
  const { left = 0, top = 0, width = Math.min(280, pageWidth), height = Math.min(defaultHeight, pageHeight) } = options
  if (![left, top, width, height].every(Number.isFinite) || width <= 0 || height <= 0) throw new RangeError('Invalid PDF element placement.')
  return [left / pageWidth, top / pageHeight, (left + width) / pageWidth, (top + height) / pageHeight]
}

function insertionBounds(page: Pick<FPdfPage, 'getGeometry'>, options: PdfPageElementPlacement, preset: PdfElementInsertionPreset): PdfAnnotationBounds {
  const defaults = pdfDefaultElementInsertionPlacement(page.getGeometry(), preset)
  return projectedPdfElementBounds(page, { ...options, left: options.left ?? defaults.left, top: options.top ?? defaults.top,
    width: options.width ?? defaults.width, height: options.height ?? defaults.height }, 1)
}

function insert(page: StructuredPage, options: PdfPageElementPlacement, body: PdfStructuredContent, preset: PdfElementInsertionPreset,
  text?: PdfBlockTextStyle & Pick<PdfContentObjectInput, 'autoFit' | 'autoFitMinHeight'>): string {
  const { id, index, rotation } = options
  const inserted = page.addContentObject(withPdfTextInsertionDefaults({ kind: body.kind, body, bounds: insertionBounds(page, options, preset), angle: rotation,
    ...textBoxStyle(text ?? {}), ...(text?.autoFit === undefined ? {} : { autoFit: text.autoFit }),
    ...(text?.autoFitMinHeight === undefined ? {} : { autoFitMinHeight: text.autoFitMinHeight }) }, page.getGeometry()), { id, index })
  if (!inserted) throw new Error('PDF content insertion was not accepted.')
  return inserted
}

export interface PdfElementTransform {
  readonly left: number
  readonly top: number
  readonly width: number
  readonly height: number
  readonly rotation: number
  readonly flipX: boolean
  readonly flipY: boolean
}

export type PdfElementTransformInput = Omit<PdfElementTransform, 'flipX' | 'flipY'> & Partial<Pick<PdfElementTransform, 'flipX' | 'flipY'>>
type TransformPage = Pick<StructuredPage, 'getGeometry' | 'getContentObjects' | 'updateContentObject'> & Partial<Pick<FPdfPage, 'moveContentObject' | 'getElementOrder' | 'moveElement'>>

export function pdfTransformSnapshot(page: Pick<TransformPage, 'getGeometry'>, object: PdfContentObject): PdfElementTransform {
  const { bounds: [left, top, right, bottom], angle, flipX, flipY } = object
  const [width, height] = pdfElementPageSize(page)
  return Object.freeze({ left: left * width, top: top * height, width: (right - left) * width,
    height: (bottom - top) * height, rotation: angle, flipX, flipY: flipY ?? false })
}

/** Validate and snapshot the entire request before dispatching one content edit.
 * Keep unchanged fractional bounds intact across point conversions. */
export function pdfTransformPatch(page: Pick<TransformPage, 'getGeometry'>, object: PdfContentObject, input: PdfElementTransformInput) {
  const before = pdfTransformSnapshot(page, object)
  const { left, top, width, height, rotation, flipX = before.flipX, flipY = before.flipY } = input
  if (![left, top, width, height, rotation].every(Number.isFinite) || typeof flipX !== 'boolean' || typeof flipY !== 'boolean'
    || (object.kind === PdfObjectKind.LINE ? width < 0 || height < 0 || width + height <= 0 : width <= 0 || height <= 0)) {
    throw new RangeError('Invalid PDF element transform.')
  }
  const patch: Partial<PdfContentObjectInput> = {}
  if (left !== before.left || top !== before.top || width !== before.width || height !== before.height) {
    const [w, h] = pdfElementPageSize(page)
    patch.bounds = [left / w, top / h, (left + width) / w, (top + height) / h]
  }
  const angle = ((rotation % 360) + 360) % 360
  if (angle !== before.rotation) patch.angle = angle
  if (flipX !== before.flipX) patch.flipX = flipX
  if (flipY !== before.flipY) patch.flipY = flipY
  return patch
}

export abstract class FPdfTransformable<Page extends TransformPage> {
  protected readonly page: Page
  protected readonly id: string
  constructor(page: Page, id: string) { this.page = page; this.id = id }
  getId(): string { return this.id }
  protected abstract currentObject(): Readonly<PdfContentObject>
  isVisible(): boolean { return this.currentObject().visible !== false }
  isLocked(): boolean { return !!this.currentObject().locked }
  setVisible(visible: boolean): this { return this.setState('visible', visible) }
  setLocked(locked: boolean): this { return this.setState('locked', locked) }
  private setState(key: 'visible' | 'locked', value: boolean): this {
    if (typeof value !== 'boolean') throw new TypeError('Invalid PDF object state.')
    const current = key === 'visible' ? this.isVisible() : this.isLocked()
    if (current !== value && !this.page.updateContentObject(this.id, { [key]: value })) throw new Error('PDF object state was not accepted.')
    return this
  }
  getTransform(): PdfElementTransform { return pdfTransformSnapshot(this.page, this.currentObject()) }
  setTransform(transform: PdfElementTransformInput): this {
    const object = this.currentObject(), fingerprint = JSON.stringify(object)
    const patch = pdfTransformPatch(this.page, object, transform)
    if (JSON.stringify(this.currentObject()) !== fingerprint) throw new Error('PDF content changed while preparing the transform.')
    if (Object.keys(patch).length && !this.page.updateContentObject(this.id, patch)) throw new Error('PDF transform was not accepted.')
    return this
  }
  setPosition(left: number, top: number): this { return this.setTransform({ ...this.getTransform(), left, top }) }
  setSize(width: number, height: number): this { return this.setTransform({ ...this.getTransform(), width, height }) }
  setRotation(rotation: number): this { return this.setTransform({ ...this.getTransform(), rotation }) }
  bringForward(): this { return this.move((index, count) => Math.min(index + 1, count - 1)) }
  bringToFront(): this { return this.move((_index, count) => count - 1) }
  sendBackward(): this { return this.move(index => Math.max(index - 1, 0)) }
  sendToBack(): this { return this.move(() => 0) }

  private move(destination: (index: number, count: number) => number): this {
    this.currentObject()
    if (this.page.getElementOrder && this.page.moveElement) {
      const order = this.page.getElementOrder(), index = order.findIndex(slot => slot.layer === 'content' && slot.id === this.id)
      const target = destination(index, order.length)
      if (index < 0 || target !== index && !this.page.moveElement('content', this.id, target)) throw new Error('PDF content reorder was not accepted.')
      return this
    }
    const objects = this.page.getContentObjects(), index = objects.findIndex(object => object.id === this.id)
    const target = destination(index, objects.length)
    if (target !== index && !this.page.moveContentObject?.(this.id, target)) throw new Error('PDF content reorder was not accepted.')
    return this
  }
}

export abstract class FPdfEditableElement<Data extends PdfContentObject> extends FPdfTransformable<StructuredPage> {
  abstract getData(): Readonly<Data>
  protected currentObject(): Readonly<Data> { return this.getData() }
  setDirection(direction: PdfContentObject['direction']): this { return this.change({ direction }) }
  remove(): void {
    this.getData()
    if (!this.page.removeContentObject(this.id)) throw new Error('PDF content removal was not accepted.')
  }

  protected change(patch: Partial<PdfContentObjectInput>, expected?: PdfContentObject): this {
    const data = this.getData(), fingerprint = JSON.stringify(data)
    if (expected && JSON.stringify(expected) !== fingerprint) throw new Error('PDF content changed while preparing the update.')
    const current = normalizeContentObject(data), next = normalizeContentObject({ ...current, ...patch })
    if (JSON.stringify(this.getData()) !== fingerprint) throw new Error('PDF content changed while preparing the update.')
    // Publish only changed normalized fields. Sending the full candidate would
    // incorrectly request an image-source update for every structured element.
    const normalizedPatch = Object.freeze(Object.fromEntries((Object.keys(next) as Array<keyof PdfContentObjectInput>)
      .filter(key => JSON.stringify(current[key]) !== JSON.stringify(next[key])).map(key => [key, next[key]])))
    if (Object.keys(normalizedPatch).length && !this.page.updateContentObject(this.id, normalizedPatch)) {
      throw new Error('PDF content update was not accepted.')
    }
    return this
  }


}

export type PdfShapeKind = 'rectangle' | 'line' | 'ellipse'

/** Live handle for the project's native vector primitives. Charts own a
 * rectangle carrier but expose a chart handle and must never enter this list. */
export class FPdfShape extends FPdfTransformable<StructuredPage> {
  private readonly kind: PdfShapeKind
  constructor(page: StructuredPage, id: string, kind: PdfShapeKind) { super(page, id); this.kind = kind }
  getType(): PdfShapeKind { return this.kind }
  protected currentObject(): Readonly<PdfContentObject> {
    const shape = this.page.getContentObjects().find(item => item.id === this.id && item.kind === this.kind && !item.chart)
    if (!shape) throw new Error('PDF shape no longer exists.')
    return shape
  }
  getData(): Readonly<PdfContentObject> { return structuredClone(this.currentObject()) }
  remove(): void {
    this.currentObject()
    if (!this.page.removeContentObject(this.id)) throw new Error('PDF shape removal was not accepted.')
  }
}

abstract class FPdfStructuredElement<Body extends PdfStructuredContent> extends FPdfEditableElement<PdfContentObject & { body: Body }> {
  protected abstract readonly kind: Body['kind']
  getType(): Body['kind'] { return this.kind }

  getData(): Readonly<PdfContentObject & { body: Body }> {
    const element = this.page.getContentObjects().find(object => object.id === this.getId() && object.kind === this.kind && object.body?.kind === this.kind)
    if (!element) throw new Error('PDF content element no longer exists.')
    const normalized = normalizeContentObject(element)
    return Object.freeze({ ...normalized, id: element.id, basisRotation: element.basisRotation, body: normalized.body as Body })
  }

  getTextListStyle(recordId: string): PdfTextListStyle | null { return pdfTextRecordListStyle(this.getData().body, recordId) }
  /** Change one paragraph's marker while retaining its object, content and stable record ID. */
  setTextListStyle(recordId: string, style: PdfTextListStyle | null): this {
    const before = this.getData()
    return this.change({ body: formatPdfTextList(before.body, style, recordId) }, before)
  }

}

export interface PdfTextBoxInsertOptions extends PdfPageElementPlacement, PdfBlockTextStyle {
  readonly text: string
  readonly textAnchor?: PdfTextAnchor
  readonly autoFit?: PdfContentObjectInput['autoFit']
  readonly autoFitMinHeight?: number
}

export interface PdfTextBoxRun extends PdfBlockTextStyle { readonly text: string; readonly start: number; readonly end: number }

export const PdfTextAnchor = Object.freeze({ START: 'start', MIDDLE: 'middle', END: 'end' } as const)
export type PdfTextAnchor = typeof PdfTextAnchor[keyof typeof PdfTextAnchor]

function textBoxAlignment(anchor: PdfTextAnchor): PdfContentObject['alignment'] {
  if (anchor === PdfTextAnchor.START) return 'left'
  if (anchor === PdfTextAnchor.MIDDLE) return 'center'
  if (anchor === PdfTextAnchor.END) return 'right'
  throw new TypeError('Invalid PDF text anchor.')
}

function textBoxStyle(style: PdfBlockTextStyle): Partial<PdfContentObjectInput> {
  return {
    ...(style.fontFamily === undefined ? {} : { fontName: style.fontFamily }),
    ...(style.fontSize === undefined ? {} : { fontSize: style.fontSize }),
    ...(style.horizontalScale === undefined ? {} : { horizontalScale: style.horizontalScale }),
    ...(style.charSpacing === undefined ? {} : { charSpacing: style.charSpacing }),
    ...(style.fill === undefined ? {} : { textColor: pdfStructuredRgb(style.fill) }),
    ...(style.baseline === undefined ? {} : { baseline: style.baseline }),
    ...(style.textBackgroundColor === undefined ? {} : { textBackgroundColor: style.textBackgroundColor === null ? null : pdfStructuredRgb(style.textBackgroundColor) }),
    ...Object.fromEntries((['bold', 'italic', 'underline', 'strikeout'] as const)
      .filter(key => style[key] !== undefined).map(key => [key, style[key]])),
  }
}

/** Facade over the same simple text object created by the PDF Canvas. */
export class FPdfTextBox extends FPdfEditableElement<PdfContentObject> {
  getType(): 'text' { return 'text' }
  getData(): Readonly<PdfContentObject> {
    const box = this.page.getContentObjects().find(object => object.id === this.getId() && object.kind === PdfObjectKind.TEXT && !object.wordArt)
    if (!box) throw new Error('PDF text box no longer exists.')
    return Object.freeze({ ...normalizeContentObject(box), id: box.id, basisRotation: box.basisRotation })
  }
  getText(): string { return this.getData().text }
  /** The 1.6.3 renderer uses a horizontal fallback; paragraph alignment wins.
   * Keep the project's existing alignment storage and native file contract. */
  getTextAnchor(): PdfTextAnchor {
    const { alignment } = this.getData()
    return alignment === 'center' ? PdfTextAnchor.MIDDLE : alignment === 'right' ? PdfTextAnchor.END : PdfTextAnchor.START
  }
  setTextAnchor(anchor: PdfTextAnchor): this { return this.change({ alignment: textBoxAlignment(anchor) }) }
  getTextRuns(): readonly PdfTextBoxRun[] {
    const data = this.getData(), record = pdfTextBoxRecord(pdfTextBoxContent(data.text, data.body))
    return Object.freeze(pdfTextRecordRuns(record).map(run => Object.freeze({ fontFamily: data.fontName, fontSize: data.fontSize,
      fill: data.textColor, bold: data.bold, italic: data.italic, underline: data.underline, strikeout: data.strikeout,
      baseline: data.baseline ?? 'normal', textBackgroundColor: data.textBackgroundColor ?? null,
      horizontalScale: data.horizontalScale ?? 100, charSpacing: data.charSpacing ?? 0,
      ...run.textStyle, start: run.start, end: run.end, text: record.text.slice(run.start, run.end) })))
  }
  setText(text: string): this {
    const data = this.getData()
    return this.change(data.body?.kind === PdfObjectKind.PARAGRAPH ? { body: replacePdfTextBoxText(data.body, text) } : { text }, data)
  }
  getTextListStyle(recordId?: string): PdfTextListStyle | null {
    const data = this.getData(), body = pdfTextBoxContent(data.text, data.body), id = recordId ?? body.blocks[0]?.id
    return id === undefined ? null : pdfTextRecordListStyle(body, id)
  }
  setTextListStyle(style: PdfTextListStyle | null, recordId?: string): this {
    const before = this.getData(), body = pdfTextBoxContent(before.text, before.body)
    const next = body.blocks.length ? body : { ...body, blocks: [{ id: 'text', text: '' }] }
    return this.change({ body: formatPdfTextList(next, style, recordId ?? next.blocks[0]!.id) }, before)
  }
  setTextStyle(style: PdfBlockTextStyle, range?: { start: number; end: number }): this {
    const before = this.getData()
    if (!range && !before.body) return this.change(textBoxStyle(style), before)
    const body = pdfTextBoxContent(before.text, before.body)
    const next = formatPdfTextBoxContent(body, style, range)
    return next === body ? this : this.change({ ...(range ? {} : textBoxStyle(style)), body: next }, before)
  }
}

export function insertPdfTextBox(page: StructuredPage, options: PdfTextBoxInsertOptions): FPdfTextBox {
  if (typeof options.text !== 'string') throw new TypeError('PDF text box requires text.')
  const id = page.addContentObject(withPdfTextInsertionDefaults({ kind: 'text', text: options.text, bounds: insertionBounds(page, options, { kind: 'text' }),
    angle: options.rotation, ...textBoxStyle(options),
    ...(options.autoFit === undefined ? {} : { autoFit: options.autoFit }),
    ...(options.autoFitMinHeight === undefined ? {} : { autoFitMinHeight: options.autoFitMinHeight }),
    ...(options.textAnchor === undefined ? {} : { alignment: textBoxAlignment(options.textAnchor) }) }, page.getGeometry()), { id: options.id, index: options.index })
  if (!id) throw new Error('PDF text-box insertion was not accepted.')
  return new FPdfTextBox(page, id)
}

export function getPdfTextBoxes(page: StructuredPage): readonly FPdfTextBox[] {
  return page.getContentObjects().filter(object => object.kind === PdfObjectKind.TEXT && !object.wordArt).map(object => new FPdfTextBox(page, object.id))
}

/** Story-backed editable PDF paragraph frame. */
export class FPdfParagraph extends FPdfStructuredElement<PdfParagraphContent> {
  protected readonly kind = 'paragraph'
  getBlocks(): readonly PdfParagraphBlock[] { return this.getData().body.blocks }
  appendBlock(block: PdfParagraphBlockInput): this { return this.insertBlock(this.getBlocks().length, block) }
  insertBlock(index: number, block: PdfParagraphBlockInput): this {
    const blocks = this.getBlocks()
    return this.change({ body: { kind: 'paragraph', blocks: insertPdfRecord(blocks, index, { ...block, id: block.id ?? nextPdfRecordId('paragraph', blocks) }) } })
  }
  removeBlock(id: string): this { return this.updateBlock(id, () => undefined) }
  /** Splits the UTF-16 selection into a new paragraph and returns its stable ID. */
  splitBlock(id: string, start: number, end = start): string {
    const next = splitPdfTextRecord(this.getBlocks(), id, start, end)
    this.change({ body: { kind: 'paragraph', blocks: next.records } })
    return next.id
  }
  enterBlock(id: string, start: number, end = start): string {
    const current = this.getData(), next = enterPdfTextRecord(current.body.blocks, id, start, end)
    this.change({ body: { ...current.body, blocks: next.records } }, current)
    return next.id
  }
  /** Applies a boundary Backspace/Delete in one transaction and returns the surviving caret. */
  deleteBlockBoundary(id: string, direction: PdfTextDeleteDirection, start: number, end = start): PdfTextRecordSelection | null {
    const current = this.getData(), next = deletePdfTextRecordBoundary(current.body.blocks, id, direction, start, end)
    if (!next) return null
    this.change({ body: { ...current.body, blocks: next.records } }, current)
    return Object.freeze({ id: next.id, offset: next.offset })
  }
  moveBlock(id: string, index: number): this { return this.change({ body: { kind: 'paragraph', blocks: movePdfRecord(this.getBlocks(), id, index) } }) }
  setBlockText(id: string, text: string): this { return this.updateBlock(id, block => updatePdfTextRecord(block, text)) }
  setBlockStyle(id: string, style: PdfParagraphStyle): this { return this.updateBlock(id, block => ({ ...block, style: { ...block.style, ...style } })) }
  setBlockTextStyle(id: string, textStyle: PdfBlockTextStyle): this { return this.updateBlock(id, block => setPdfTextRecordStyle(block, textStyle)) }
  /** Replaces full UTF-16 run coverage, or restores the record's uniform default when omitted. */
  setBlockTextRuns(id: string, textRuns: readonly PdfTextRun[] | undefined): this { return this.updateBlock(id, block => ({ ...block, textRuns })) }
  setBlockTextRangeStyle(id: string, start: number, end: number, style: PdfBlockTextStyle): this {
    return this.updateBlock(id, block => setPdfTextRecordRangeStyle(block, start, end, style))
  }
  private updateBlock(id: string, update: (block: PdfParagraphBlock) => PdfParagraphBlock | undefined): this {
    return this.change({ body: { kind: 'paragraph', blocks: updatePdfRecord(this.getBlocks(), id, update) } })
  }
}

/** Semantic list with stable item identities and derived markers. */
export class FPdfList extends FPdfStructuredElement<PdfListContent> {
  protected readonly kind = 'list'
  getItems(): readonly PdfListItem[] { return this.getData().body.items }
  appendItem(item: PdfListItemInput): this { return this.insertItem(this.getItems().length, item) }
  insertItem(index: number, item: PdfListItemInput): this {
    const body = this.getData().body
    return this.change({ body: { ...body, items: insertPdfRecord(body.items, index, {
      ...item, id: item.id ?? nextPdfRecordId('item', body.items), level: item.level ?? 0,
    }) } })
  }
  removeItem(id: string): this {
    const body = this.getData().body
    return this.change({ body: { ...body, items: removePdfListItem(body.items, id) } })
  }
  /** Splits the UTF-16 selection into the next list item, retaining level and formatting. */
  splitItem(id: string, start: number, end = start): string {
    const body = this.getData().body
    const next = splitPdfTextRecord(body.items, id, start, end, 'item')
    this.change({ body: { ...body, items: next.records } })
    return next.id
  }
  /** Applies Enter, retaining the same identity when an empty item lowers or exits the list. */
  enterItem(id: string, start: number, end = start): string {
    const body = this.getData().body
    const next = enterPdfListItem(body.items, id, start, end)
    this.change({ body: { ...body, items: next.records } })
    return next.id
  }
  /** Lowers/exits or merges a list item at its UTF-16 boundary, retaining descendant hierarchy. */
  deleteItemBoundary(id: string, direction: PdfTextDeleteDirection, start: number, end = start): PdfTextRecordSelection | null {
    const current = this.getData(), next = deletePdfListItemBoundary(current.body.items, id, direction, start, end)
    if (!next) return null
    this.change({ body: { ...current.body, items: next.records } }, current)
    return Object.freeze({ id: next.id, offset: next.offset })
  }
  /** Converts a root item to ordinary text, or restores its list marker. */
  setItemParagraph(id: string, paragraph: boolean): this {
    const body = this.getData().body
    return this.change({ body: { ...body, items: setPdfListItemParagraph(body.items, id, paragraph) } })
  }
  moveItem(id: string, direction: 'up' | 'down'): this {
    if (direction !== 'up' && direction !== 'down') throw new RangeError('Invalid PDF list move direction.')
    const body = this.getData().body
    return this.change({ body: { ...body, items: movePdfListItem(body.items, id, direction === 'up' ? -1 : 1) } })
  }
  setItemText(id: string, text: string): this { return this.updateItem(id, item => updatePdfTextRecord(item, text)) }
  setItemStyle(id: string, style: PdfParagraphStyle): this { return this.updateItem(id, item => ({ ...item, style: { ...item.style, ...style } })) }
  setItemTextStyle(id: string, textStyle: PdfBlockTextStyle): this { return this.updateItem(id, item => setPdfTextRecordStyle(item, textStyle)) }
  setItemTextRuns(id: string, textRuns: readonly PdfTextRun[] | undefined): this { return this.updateItem(id, item => ({ ...item, textRuns })) }
  setItemTextRangeStyle(id: string, start: number, end: number, style: PdfBlockTextStyle): this {
    return this.updateItem(id, item => setPdfTextRecordRangeStyle(item, start, end, style))
  }
  changeItemLevel(id: string, level: number): this {
    const body = this.getData().body
    return this.change({ body: { ...body, items: setPdfListItemLevel(body.items, id, level) } })
  }
  setPreset(preset: PdfListPreset): this {
    const body = this.getData().body
    const listKind = preset.startsWith('ordered') ? 'ordered' : 'unordered'
    return this.change({ body: { ...body, preset, listKind, startNumber: listKind === 'ordered' ? body.startNumber : 1 } })
  }
  setStartNumber(startNumber: number): this {
    const body = this.getData().body
    if (body.listKind !== 'ordered') throw new TypeError('Only ordered PDF lists have a start number.')
    return this.change({ body: { ...body, startNumber } })
  }
  private updateItem(id: string, update: (item: PdfListItem) => PdfListItem): this {
    const body = this.getData().body
    return this.change({ body: { ...body, items: updatePdfRecord(body.items, id, update) } })
  }
}

/** Reference to one table cell; row and column edits do not retarget this handle. */
export class FPdfTableCell {
  private readonly table: FPdfTable
  private readonly id: string
  constructor(table: FPdfTable, id: string) { this.table = table; this.id = id }
  getId(): string { return this.id }
  getText(): string { return this.getData().text }
  getStyle(): Readonly<PdfTableCellStyle> { return this.getData().style ?? Object.freeze({}) }
  /** Native appearance after applying the table theme, defaults and local overrides. */
  getResolvedStyle(): Promise<Readonly<PdfTableCellStyle>> { return this.table.getResolvedCellStyle(this.id) }
  getTextStyle(): Readonly<PdfTableCellTextStyle> {
    const { fontFamily, fontSize, horizontalScale, charSpacing, bold, italic, underline, strikeout, baseline, textBackgroundColor } = this.getStyle()
    return Object.freeze({ fontFamily, fontSize, horizontalScale, charSpacing, bold, italic, underline, strikeout, baseline, textBackgroundColor })
  }
  getListStyle(): PdfTextListStyle | null { return this.table.getTextListStyle(this.id) }
  setListStyle(style: PdfTextListStyle | null): this { this.table.setTextListStyle(this.id, style); return this }
  setText(text: string): this { this.table.updateCell(this.id, cell => ({ ...cell, text })); return this }
  setStyle(style: PdfTableCellStyle): this { this.table.updateCell(this.id, cell => ({ ...cell, style: patchPdfCellStyle(cell.style, style) })); return this }
  /** Removes local appearance overrides so the cell uses its table theme and inherited text style. */
  clearStyle(): this { this.table.updateCell(this.id, ({ style: _style, ...cell }) => cell); return this }
  /** Sets typography without changing the cell background, text color, margins or borders. */
  setTextStyle(style: PdfTableCellTextStyle): this {
    const { fontFamily, fontSize, horizontalScale, charSpacing, bold, italic, underline, strikeout, baseline, textBackgroundColor } = style
    const patch = Object.fromEntries(Object.entries({ fontFamily, fontSize, horizontalScale, charSpacing, bold, italic, underline, strikeout, baseline, textBackgroundColor })
      .filter(([key]) => Object.prototype.hasOwnProperty.call(style, key)))
    return this.setStyle(patch)
  }
  /** Restores inherited typography while retaining layout and theme overrides. */
  clearTextStyle(): this {
    this.table.updateCell(this.id, cell => {
      const { fontFamily: _family, fontSize: _size, bold: _bold, italic: _italic,
        horizontalScale: _scale, charSpacing: _spacing,
        underline: _underline, strikeout: _strikeout, baseline: _baseline, textBackgroundColor: _background, ...style } = cell.style ?? {}
      return { ...cell, style }
    })
    return this
  }
  private getData(): PdfTableCell {
    const cell = this.table.getData().body.cells.find(cell => cell.id === this.id)
    if (!cell) throw new RangeError('PDF table cell no longer exists.')
    return cell
  }
}

/** Editable PDF table with row-major cells, merged ranges, and local styles. */
export class FPdfTable extends FPdfStructuredElement<PdfTableContent> {
  protected readonly kind = 'table'
  getRowCount(): number { return this.getData().body.rowCount }
  getColumnCount(): number { return this.getData().body.columnCount }
  async getResolvedCellStyle(id: string): Promise<Readonly<PdfTableCellStyle>> {
    if (!this.page.getContentLayout || !this.page.getRevision) throw new Error('PDF table layout is unavailable.')
    const revision = this.page.getRevision()
    const table = this.getData().body
    const index = table.cells.findIndex(cell => cell.id === id)
    if (index < 0) throw new RangeError('PDF table cell no longer exists.')
    const anchor = this.getCell(Math.floor(index / table.columnCount), index % table.columnCount).getId()
    const records = await this.page.getContentLayout(this.getId())
    if (revision !== this.page.getRevision()) throw new Error('PDF table changed during layout.')
    const style = records.find(record => record.id === anchor)?.cellStyle
    if (!style) throw new Error('PDF table cell style is unavailable.')
    return style
  }
  getCell(row: number, column: number): FPdfTableCell {
    const table = this.getData().body
    pdfTableIndex(table, row, column)
    const range = pdfTableRangeAtCell(table, { row, column })
    return new FPdfTableCell(this, table.cells[range.top * table.columnCount + range.left]!.id)
  }
  /** Returns the next editable cell; forward past the final cell inserts one row in one transaction. */
  navigateCell(row: number, column: number, direction: 'forward' | 'backward'): FPdfTableCell {
    const current = this.getData().body
    const next = navigatePdfTableCell(current, { row, column }, direction)
    const id = next.table.cells[next.cell.row * next.table.columnCount + next.cell.column]!.id
    if (next.table !== current) this.change({ body: next.table })
    // A command listener may insert/remove rows after this transaction. Keep
    // the planned cell identity instead of resolving the old coordinates again.
    return new FPdfTableCell(this, id)
  }
  getTheme(): Readonly<PdfTableTheme> { return this.getData().body.theme ?? Object.freeze({}) }
  setTheme(theme: PdfTableTheme): this { return this.change({ body: { ...this.getData().body, theme } }) }
  /** Restores the default table appearance without removing cell formatting or contents. */
  clearTheme(): this { return this.change({ body: { ...this.getData().body, theme: undefined } }) }
  resize(rowCount: number, columnCount: number): this { return this.change({ body: resizePdfTable(this.getData().body, rowCount, columnCount) }) }
  insertRow(index: number): this { return this.change({ body: changePdfTableAxis(this.getData().body, 'row', index, 'insert') }) }
  insertColumn(index: number): this { return this.change({ body: changePdfTableAxis(this.getData().body, 'column', index, 'insert') }) }
  /** Removes a row; removing the final row deletes the table and invalidates this handle. */
  removeRow(index: number): this {
    const table = this.getData().body
    pdfTableIndex(table, index, 0)
    if (table.rowCount === 1) { this.remove(); return this }
    return this.change({ body: changePdfTableAxis(table, 'row', index, 'remove') })
  }
  /** Removes a column; removing the final column deletes the table and invalidates this handle. */
  removeColumn(index: number): this {
    const table = this.getData().body
    pdfTableIndex(table, 0, index)
    if (table.columnCount === 1) { this.remove(); return this }
    return this.change({ body: changePdfTableAxis(table, 'column', index, 'remove') })
  }
  merge(range: PdfTableRange): this { return this.change({ body: mergePdfTableCells(this.getData().body, range) }) }
  split(row: number, column: number): this { return this.change({ body: splitPdfTableCell(this.getData().body, row, column) }) }
  setRowHeight(index: number, height: number): this { return this.setAxisSize('rowSizes', index, height) }
  setColumnWidth(index: number, width: number): this { return this.setAxisSize('columnSizes', index, width) }

  /** @internal Updates the durable cell owned by this table. */
  updateCell(id: string, update: (cell: PdfTableCell) => PdfTableCell): void {
    const current = this.getData(), body = current.body
    this.change({ body: { ...body, cells: updatePdfRecord(body.cells, id, update) } }, current)
  }

  private setAxisSize(axis: 'rowSizes' | 'columnSizes', index: number, size: number): this {
    const { body, basisRotation } = this.getData(), placement = this.getTransform()
    const odd = (this.page.getGeometry().rotation - basisRotation + 360) % 180 !== 0
    const dimension = (axis === 'rowSizes') !== odd ? 'height' : 'width'
    const { sizes, extent } = setPdfTableAxisSize(body[axis], index, size, placement[dimension])
    const next = { ...placement, [dimension]: extent }
    return this.change({ body: { ...body, [axis]: sizes }, bounds: projectedPdfElementBounds(this.page, next, 1) })
  }
}

export function insertPdfParagraph(page: StructuredPage, options: PdfParagraphInsertOptions): FPdfParagraph {
  return new FPdfParagraph(page, insert(page, options, { kind: 'paragraph', blocks: [{ id: 'paragraph-1', text: options.text }] }, { kind: 'paragraph' }, options))
}
export function insertPdfList(page: StructuredPage, options: PdfListInsertOptions): FPdfList {
  return new FPdfList(page, insert(page, options, { kind: 'list', listKind: options.kind, preset: options.preset,
    startNumber: 1, items: [{ id: 'item-1', text: options.text, level: 0 }] }, { kind: 'list' }, options))
}
export function insertPdfTable(page: StructuredPage, options: PdfTableInsertOptions): FPdfTable {
  const { rowCount, columnCount, cellTexts, defaultCellStyle, styleId, options: themeOptions, snapshot } = options
  const table = newPdfTable(rowCount, columnCount, cellTexts, defaultCellStyle)
  // Retain the accepted four palette aliases; modern and custom styles use the fixed creation defaults.
  const legacy = PDF_TABLE_THEMES.some(id => id === styleId)
  const theme: PdfTableTheme = { styleId: styleId ?? snapshot?.id ?? table.theme!.styleId,
    options: themeOptions ?? (legacy ? undefined : table.theme!.options), ...(snapshot ? { snapshot } : {}) }
  return new FPdfTable(page, insert(page, options, { ...table,
    ...(defaultCellStyle ? { defaultCellStyle } : {}), theme }, { kind: 'table', rows: rowCount, columns: columnCount }, options))
}
export function getPdfParagraphs(page: StructuredPage): readonly FPdfParagraph[] {
  return page.getContentObjects().filter(object => object.kind === PdfObjectKind.PARAGRAPH).map(object => new FPdfParagraph(page, object.id))
}
export function getPdfLists(page: StructuredPage): readonly FPdfList[] {
  return page.getContentObjects().filter(object => object.kind === PdfObjectKind.LIST).map(object => new FPdfList(page, object.id))
}
export function getPdfTables(page: StructuredPage): readonly FPdfTable[] {
  return page.getContentObjects().filter(object => object.kind === PdfObjectKind.TABLE).map(object => new FPdfTable(page, object.id))
}
