import { createBlankDocument, createDocumentDefaultStyle, type DocumentBlock, type DocumentModel } from '../../domain/model.ts'
import type { SheetShapeText, SheetShapeTextRun } from '../../domain/sheet-shapes.ts'

export function sheetShapeTextBlocks(text: SheetShapeText): DocumentBlock[] {
  if (text.document) return text.document.blocks
  const defaults = createDocumentDefaultStyle(), source = text.runs?.length ? text.runs : [{ text: text.text }], blocks: DocumentBlock[] = []
  let offset = 0, runs: DocumentBlock['runs'] = [], index = 0
  const run = (content: string, style: SheetShapeTextRun) => ({ ...defaults.text, id: `shape-run-${offset++}`, text: content, fontFamily: style.fontFamily ?? text.fontFamily ?? 'Arial', fontSize: (style.fontSize ?? text.fontSize ?? 14) * .75,
    color: style.color ?? text.color ?? '#000000', bold: style.bold ?? text.bold ?? false, italic: style.italic ?? text.italic ?? false, underline: style.underline ?? text.underline ?? false, strike: style.strike ?? text.strike ?? false,
    ...(style.hyperlink ? { href: style.hyperlink } : {}),
    ...(style.fill || style.stroke ? { metadata: { shapeTextFill: style.fill, shapeTextStroke: style.stroke } } : {}) }),
    commit = () => { blocks.push({ id: `shape-paragraph-${index++}`, type: 'paragraph', level: 0, runs: runs.length ? runs : [run('', { text: '' })], style: { align: text.align === 'distributed' ? 'justify' : text.align ?? 'left', indent: 0, lineHeight: 1.2 * (1 - (text.lineSpaceReduction ?? 0) / 100000), spaceBefore: 0, spaceAfter: 0, wordWrap: text.wrap !== false }, metadata: {} }); runs = [] }
  for (const sourceRun of source) {
    const parts = sourceRun.text.replace(/\r\n/g, '\n').split('\n')
    for (const [part, content] of parts.entries()) {
      if (part) commit()
      // Splitting a run that begins with a newline must not append an empty,
      // unformatted run to the preceding nonempty paragraph.
      if (content || !runs.length || parts.length === 1) runs.push(run(content, sourceRun))
    }
  }
  commit(); return blocks
}

export function sheetShapeTextDocument(text: SheetShapeText): DocumentModel {
  if (text.document) return JSON.parse(JSON.stringify(text.document)) as DocumentModel
  return { ...createBlankDocument(), blocks: sheetShapeTextBlocks(text) }
}
