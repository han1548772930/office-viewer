import { PDF_WORKBENCH_ACTIONS as actions } from './pdf-workbench-actions.ts'

// These are menu keys, not replacements for our public command IDs. In particular
// the visibility group is case-sensitive and the image flip factories return
// canvas keys, even when the schema slot is under the image ribbon.
const tabs = new Map([
  ['comment', 'pdf.ribbon.annotations'], ['text', 'pdf.ribbon.text'],
  ['table', 'pdf.ribbon.table'], ['image', 'pdf.ribbon.image'],
])
const groups = new Map([
  ['pdf-history', 'ribbon.start.history'], ['pdf-reading', 'pdf.start.mode'], ['pdf-page-organization', 'pdf.start.pages'],
  ['pdf-insert-objects', 'ribbon.insert.media'], ['pdf-markers', 'pdf.annotations.text'], ['pdf-draw', 'pdf.annotations.ink'],
  ['pdf-view-zoom', 'ribbon.view.display'], ['pdf-view-page-layout', 'ribbon.view.Visibility'], ['pdf-file-attributes', 'ribbon.view.others'],
  ['pdf-text-font', 'pdf.text.format'], ['pdf-text-paragraph', 'pdf.text.layout'], ['pdf-text-properties', 'pdf.text.properties'],
  ['pdf-table-style', 'pdf.table.style'], ['pdf-table-cell', 'pdf.table.cell'], ['pdf-table-properties', 'pdf.table.properties'],
  ['pdf-image-source', 'pdf.image.source'], ['pdf-image-transform', 'pdf.image.transform'], ['pdf-image-properties', 'pdf.image.properties'],
])
const items = new Map<string, string>([
  ['pdf.command.undo', 'univer.command.undo'], ['pdf.command.redo', 'univer.command.redo'],
  [actions.textFont, 'doc.command.set-inline-format-font-family'], [actions.textSize, 'doc.command.set-inline-format-fontsize'],
  [actions.textBold, 'doc.command.set-inline-format-bold'], [actions.textItalic, 'doc.command.set-inline-format-italic'],
  [actions.textUnderline, 'doc.command.set-inline-format-underline'], [actions.textStrikeout, 'doc.command.set-inline-format-strikethrough'],
  [actions.textSubscript, 'doc.command.set-inline-format-subscript'], [actions.textSuperscript, 'doc.command.set-inline-format-superscript'],
  [actions.textColor, 'doc.command.set-inline-format-text-color'], [actions.textBackgroundColor, 'doc.command.set-inline-format-text-background-color'],
  [actions.textAlign, 'doc.command.align-action'], [actions.textOrderList, 'doc.command.order-list'], [actions.textBulletList, 'doc.command.bullet-list'],
  [actions.paste, 'pdf.menu.paste'], [actions.copy, 'pdf.menu.copy'], [actions.cut, 'pdf.menu.cut'],
  ['pdf-selection-mode', 'pdf.menu.tool.mode'], [actions.organizePages, 'pdf.menu.page.organizer'],
  ['pdf-insert-blank-page', 'pdf.command.insert.page'], [actions.insertTextBox, 'pdf.menu.insert.text-box'],
  [actions.insertImage, 'pdf.menu.insert.image'], [actions.insertParagraph, 'pdf.menu.insert.paragraph'],
  [actions.insertDivider, 'pdf.menu.insert.divider'], [actions.insertTable, 'pdf.menu.insert.table'], [actions.insertContentList, 'pdf.menu.insert.list'],
  [actions.annotationHighlight, 'pdf.menu.tool.highlight'], [actions.annotationUnderline, 'pdf.menu.tool.underline'],
  [actions.annotationStrikeout, 'pdf.menu.tool.strikeout'], [actions.annotationInk, 'pdf.menu.tool.ink'], ['pdf-ink-options', 'pdf.menu.tool.ink-options'],
  ['pdf-view-zoom-menu', 'pdf.menu.view.zoom'], [actions.fullscreen, 'pdf.menu.view.fullscreen'],
  [actions.toggleAnnotations, 'pdf.menu.view.annotations'], ['pdf-page-layout-continuous', 'pdf.menu.view.continuous-scroll'],
  [actions.objectProperties, 'pdf.operation.toggle-inspector'], [actions.tableTheme, 'pdf.menu.table.theme'],
  [actions.tableVerticalAlign, 'pdf.menu.table.vertical-align'], [actions.tableCellFill, 'pdf.menu.table.fill'],
  [actions.replaceImage, 'pdf.command.replace-image-selection'], [actions.rotateImageLeft, 'pdf.menu.image.rotate-left'],
  [actions.rotateImageRight, 'pdf.menu.image.rotate-right'], [actions.flipImageHorizontal, 'pdf.menu.canvas.flip-horizontal'],
  [actions.flipImageVertical, 'pdf.menu.canvas.flip-vertical'],
])

export const PDF_CANVAS_CONTEXT = 'pdfs.contextMenu.canvas'
export const PDF_THUMBNAIL_CONTEXT = 'pdfs.contextMenu.page-thumbnail'

const pdfCanvasMenuIds = new Map<string, string>([
  [actions.copy, 'univer.command.copy'], [actions.cut, 'univer.command.cut'], [actions.paste, 'univer.command.paste'],
  [actions.insertDefaultTextBox, 'pdf.command.insert.text-box'], ['arrange', 'pdf.menu.canvas.arrange'],
  [actions.editTextBox, 'pdf.menu.canvas.edit-text'], [actions.replaceImage, 'pdf.command.replace-image-selection'],
  [actions.flipImageHorizontal, 'pdf.menu.canvas.flip-horizontal'], [actions.flipImageVertical, 'pdf.menu.canvas.flip-vertical'],
  [actions.objectForward, 'pdf.menu.canvas.bring-forward'], [actions.objectBackward, 'pdf.menu.canvas.send-backward'],
  [actions.removeObject, 'pdf.command.delete-selection'],
])
const pdfThumbnailMenuIds = new Map<string, string>([
  [actions.copyPage, 'pdfs-ui.command.page-thumbnail.copy'], [actions.rotateLeft, 'pdfs-ui.command.page-thumbnail.rotate-counterclockwise'],
  [actions.rotateRight, 'pdfs-ui.command.page-thumbnail.rotate-clockwise'], [actions.moveEarlier, 'pdfs-ui.command.page-thumbnail.move-up'],
  [actions.moveLater, 'pdfs-ui.command.page-thumbnail.move-down'], [actions.remove, 'pdfs-ui.command.page-thumbnail.delete'],
])

/** Public menu configuration keys, indexed by the existing workbench IDs.
 * These are configuration/mount targets, not aliases for command execution. */
export const PDF_MENU_KEYS = Object.freeze({
  tabs: Object.freeze(Object.fromEntries(tabs)),
  groups: Object.freeze(Object.fromEntries(groups)),
  items: Object.freeze(Object.fromEntries(items)),
  canvas: Object.freeze(Object.fromEntries(pdfCanvasMenuIds)),
  thumbnails: Object.freeze(Object.fromEntries(pdfThumbnailMenuIds)),
  positions: Object.freeze({ canvas: PDF_CANVAS_CONTEXT, thumbnails: PDF_THUMBNAIL_CONTEXT }),
})
