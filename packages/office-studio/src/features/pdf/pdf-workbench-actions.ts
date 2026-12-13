import type { PdfDestination } from './pdf-destination.ts'

export type PdfZoom = number | 'fit-page' | 'fit-width'
export type PdfPageLayout = 'single' | 'continuous'

export const PDF_WORKBENCH_ACTIONS = Object.freeze({
  save: 'pdf.ui.save',
  saveCopy: 'pdf.ui.save-copy',
  print: 'pdf.ui.print',
  quickPrint: 'pdf.ui.quick-print',
  information: 'pdf.ui.document-information',
  inspectSignatures: 'pdf.ui.inspect-signatures',
  fileTools: 'pdf.ui.open-file-tools',
  startRecording: 'pdf.ui.start-recording',
  stopRecording: 'pdf.ui.stop-recording',
  cancelRecording: 'pdf.ui.cancel-recording',
  editRecording: 'pdf.ui.edit-recording',
  replayRecording: 'pdf.ui.replay-recording',
  importRecording: 'pdf.ui.import-recording',
  versionHistory: 'pdf.ui.version-history',
  formTools: 'pdf.ui.open-form-tools',
  redactionTools: 'pdf.ui.open-redaction-tools',
  find: 'pdf.ui.find',
  findPrevious: 'pdf.ui.find-previous',
  findNext: 'pdf.ui.find-next',
  closeFind: 'pdf.ui.close-find',
  toggleReplace: 'pdf.ui.toggle-replace',
  cancelReplacement: 'pdf.ui.cancel-replacement',
  replace: 'pdf.ui.replace',
  replaceSelection: 'pdf.ui.replace-selection',
  replacePage: 'pdf.ui.replace-page',
  replaceDocument: 'pdf.ui.replace-document',
  recognizeText: 'pdf.ui.recognize-text',
  selectText: 'pdf.ui.select-text',
  hand: 'pdf.ui.hand',
  toggleEditMode: 'pdf.ui.toggle-edit-mode',
  selectAllText: 'pdf.ui.select-all-text',
  copyText: 'pdf.ui.copy-text',
  copy: 'pdf.ui.copy',
  cut: 'pdf.ui.cut',
  paste: 'pdf.ui.paste',
  formatPainter: 'pdf.ui.format-painter',
  cancelFormatPainter: 'pdf.ui.cancel-format-painter',
  formatPainterContinuous: 'pdf.ui.format-painter-continuous',
  clearFormatting: 'pdf.ui.clear-formatting',
  annotationHighlight: 'pdf.ui.annotation-highlight',
  annotationUnderline: 'pdf.ui.annotation-underline',
  annotationStrikeout: 'pdf.ui.annotation-strikeout',
  annotationSquiggly: 'pdf.ui.annotation-squiggly',
  annotationInk: 'pdf.ui.annotation-ink',
  annotationText: 'pdf.ui.annotation-text',
  annotationStamp: 'pdf.ui.annotation-stamp',
  visualSignature: 'pdf.ui.visual-signature',
  annotationSettings: 'pdf.ui.annotation-settings',
  inkColor: 'pdf.ui.set-ink-color',
  clearInk: 'pdf.ui.clear-active-page-ink',
  toggleAnnotations: 'pdf.ui.toggle-annotations',
  annotationPanel: 'pdf.ui.annotation-panel',
  annotationState: 'pdf.ui.annotation-state',
  annotationOrder: 'pdf.ui.annotation-order',
  annotationTransform: 'pdf.ui.annotation-transform',
  moveStamp: 'pdf.ui.move-stamp',
  annotationScope: 'pdf.ui.annotation-scope',
  selectAnnotation: 'pdf.ui.select-annotation',
  editAnnotation: 'pdf.ui.edit-annotation',
  removeAnnotation: 'pdf.ui.remove-annotation',
  replyAnnotation: 'pdf.ui.reply-annotation',
  resolveAnnotation: 'pdf.ui.resolve-annotation',
  fillForms: 'pdf.ui.fill-forms',
  selectFormField: 'pdf.ui.select-form-field',
  pickFormField: 'pdf.ui.pick-form-field',
  previousField: 'pdf.ui.previous-field',
  nextField: 'pdf.ui.next-field',
  clearFields: 'pdf.ui.clear-fields',
  submitForm: 'pdf.ui.submit-form',
  resetFields: 'pdf.ui.reset-fields',
  formProperties: 'pdf.ui.form-properties',
  designForm: 'pdf.ui.design-form',
  insertFormText: 'pdf.ui.insert-form-text',
  insertCheckbox: 'pdf.ui.insert-checkbox',
  insertRadio: 'pdf.ui.insert-radio',
  insertDropdown: 'pdf.ui.insert-dropdown',
  insertList: 'pdf.ui.insert-list',
  removeFormField: 'pdf.ui.remove-form-field',
  selectObject: 'pdf.ui.select-object',
  insertDefaultTextBox: 'pdf.command.insert.text-box',
  insertTextBox: 'pdf.ui.insert-text-box',
  insertWordArt: 'pdf.ui.insert-word-art',
  insertChart: 'pdf.ui.insert-chart',
  editChart: 'pdf.ui.edit-chart',
  insertParagraph: 'pdf.ui.insert-paragraph',
  insertTable: 'pdf.ui.insert-table',
  insertContentList: 'pdf.ui.insert-content-list',
  insertDivider: 'pdf.ui.insert-divider',
  insertRectangle: 'pdf.ui.insert-rectangle',
  insertEllipse: 'pdf.ui.insert-ellipse',
  insertLine: 'pdf.ui.insert-line',
  insertImage: 'pdf.ui.insert-image',
  replaceImage: 'pdf.ui.replace-image',
  cropImage: 'pdf.ui.crop-image',
  rotateImageLeft: 'pdf.ui.rotate-image-left',
  rotateImageRight: 'pdf.ui.rotate-image-right',
  flipImageHorizontal: 'pdf.ui.flip-image-horizontal',
  flipImageVertical: 'pdf.ui.flip-image-vertical',
  objectProperties: 'pdf.ui.object-properties',
  objectState: 'pdf.ui.object-state',
  nudgeObject: 'pdf.ui.nudge-object',
  objectFront: 'pdf.ui.object-front',
  objectBack: 'pdf.ui.object-back',
  objectForward: 'pdf.ui.object-forward',
  objectBackward: 'pdf.ui.object-backward',
  removeObject: 'pdf.ui.remove-object',
  first: 'pdf.ui.first-page',
  previous: 'pdf.ui.previous-page',
  next: 'pdf.ui.next-page',
  last: 'pdf.ui.last-page',
  goToPage: 'pdf.ui.go-to-page',
  thumbnails: 'pdf.ui.toggle-thumbnails',
  organizePages: 'pdf.ui.organize-pages',
  closeOrganizer: 'pdf.ui.close-page-organizer',
  reorderPages: 'pdf.ui.reorder-pages',
  pageNumbers: 'pdf.ui.page-numbers',
  outline: 'pdf.ui.toggle-outline',
  selectBookmark: 'pdf.ui.select-bookmark',
  addBookmark: 'pdf.ui.add-bookmark',
  addChildBookmark: 'pdf.ui.add-child-bookmark',
  editBookmark: 'pdf.ui.edit-bookmark',
  moveBookmark: 'pdf.ui.move-bookmark',
  removeBookmark: 'pdf.ui.remove-bookmark',
  fitPage: 'pdf.ui.fit-page',
  fitWidth: 'pdf.ui.fit-width',
  zoomIn: 'pdf.ui.zoom-in',
  zoomOut: 'pdf.ui.zoom-out',
  fullscreen: 'pdf.ui.fullscreen',
  setZoom: 'pdf.ui.set-zoom',
  setPageLayout: 'pdf.ui.set-page-layout',
  insertBefore: 'pdf.ui.insert-before',
  insertAfter: 'pdf.ui.insert-after',
  copyPage: 'pdf.ui.copy-page',
  insertLink: 'pdf.ui.insert-link',
  editLink: 'pdf.ui.edit-link',
  moveLink: 'pdf.ui.move-link',
  removeLink: 'pdf.ui.remove-link',
  appendPdf: 'pdf.ui.append-pdf',
  appendBefore: 'pdf.ui.append-before',
  appendAfter: 'pdf.ui.append-after',
  extractPages: 'pdf.ui.extract-pages',
  splitPdf: 'pdf.ui.split-pdf',
  downloadFormats: 'pdf.ui.download-formats',
  protect: 'pdf.ui.protect',
  removeProtection: 'pdf.ui.remove-protection',
  sanitizePdf: 'pdf.ui.sanitize-pdf',
  redactRegion: 'pdf.ui.redact-region',
  redactSelectedText: 'pdf.ui.redact-selected-text',
  redactSearchHit: 'pdf.ui.redact-search-hit',
  redactSearchAll: 'pdf.ui.redact-search-all',
  redactCurrentPage: 'pdf.ui.redact-current-page',
  redactPageRange: 'pdf.ui.redact-page-range',
  redactList: 'pdf.ui.redact-list',
  selectRedactionMark: 'pdf.ui.select-redaction-mark',
  removeRedactionMark: 'pdf.ui.remove-redaction-mark',
  redactClear: 'pdf.ui.redact-clear',
  redactApply: 'pdf.ui.redact-apply',
  rotateLeft: 'pdf.ui.rotate-left',
  rotateRight: 'pdf.ui.rotate-right',
  cropPage: 'pdf.ui.crop-page',
  pageSize: 'pdf.ui.page-size',
  moveEarlier: 'pdf.ui.move-earlier',
  moveLater: 'pdf.ui.move-later',
  movePage: 'pdf.ui.move-page',
  remove: 'pdf.ui.remove',
  editTextBox: 'pdf.ui.edit-text-box',
  navigateTableCell: 'pdf.ui.navigate-table-cell',
  splitTextRecord: 'pdf.ui.split-text-record',
  navigateTextRecord: 'pdf.ui.navigate-text-record',
  deleteTextRecordBoundary: 'pdf.ui.delete-text-record-boundary',
  textFont: 'pdf.ui.text-font',
  textSize: 'pdf.ui.text-size',
  textBold: 'pdf.ui.text-bold',
  textItalic: 'pdf.ui.text-italic',
  textUnderline: 'pdf.ui.text-underline',
  textStrikeout: 'pdf.ui.text-strikeout',
  textSubscript: 'pdf.ui.text-subscript',
  textSuperscript: 'pdf.ui.text-superscript',
  textColor: 'pdf.ui.text-color',
  textBackgroundColor: 'pdf.ui.text-background-color',
  textAlign: 'pdf.ui.text-align',
  textOrderList: 'pdf.ui.text-order-list',
  textBulletList: 'pdf.ui.text-bullet-list',
  tableTheme: 'pdf.ui.table-theme',
  tableVerticalAlign: 'pdf.ui.table-vertical-align',
  tableCellFill: 'pdf.ui.table-cell-fill',
} as const)

export type PdfWorkbenchAction = typeof PDF_WORKBENCH_ACTIONS[keyof typeof PDF_WORKBENCH_ACTIONS]

export type PdfObjectNudgeDirection = 'left' | 'right' | 'up' | 'down'
export type PdfImageTransform = 'rotate-left' | 'rotate-right' | 'flip-horizontal' | 'flip-vertical'

export interface PdfWorkbenchActionParams {
  /** Keyboard object move in displayed PDF page points (default 1; Shift uses 10). */
  direction?: PdfObjectNudgeDirection
  step?: 1 | 10
  unitId: string
  pageId?: string
  /** Stable selected object captured by a contextual popup. */
  objectId?: string
  /** Normalized unrotated annotation frame and its clockwise angle on the active page. */
  annotationPlacement?: { readonly bounds: readonly [number, number, number, number]; readonly angle: number }
  tableTheme?: import('./pdf-structured-content.ts').PdfTableTheme
  /** Selected pages for batch operations; final complete order for reorderPages. */
  pageIds?: readonly string[]
  /** Select on the active canvas without jumping. Omit for panel navigation. */
  openPanel?: boolean
  /** Adopt a visible page in continuous layout without scrolling it to the top. */
  preserveScroll?: boolean
  index?: number
  stampName?: string
  value?: string | number
  zoom?: PdfZoom
  layout?: PdfPageLayout
  at?: readonly [number, number]
  /** SubmitCoordinates only. Local integer CSS pixels, independent of normalized page positions. */
  widgetPoint?: readonly [number, number]
  rows?: number
  columns?: number
  selectionStart?: number
  selectionEnd?: number
  destination?: PdfDestination
}

const actionIds: ReadonlySet<string> = new Set(Object.values(PDF_WORKBENCH_ACTIONS))
export function isPdfWorkbenchAction(id: string): id is PdfWorkbenchAction { return actionIds.has(id) }
